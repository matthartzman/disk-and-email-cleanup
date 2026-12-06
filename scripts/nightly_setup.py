#!/usr/bin/env python3
"""
nightly_setup.py - ONE-TIME setup for the nightly inbox cleanup (nightly_inbox_cleanup.py). YOU run it; Claude never sees the secrets.

What it does
  1. Asks (hidden typing) for your Gmail app password and your Comcast password, TESTS each login, and stores them
     encrypted with Windows DPAPI in  %LOCALAPPDATA%\\InboxNightly\\secrets.bin  (readable only by your Windows user
     on this PC; not in OneDrive, not in any script, not in any log).
  2. Does the Microsoft 365 device-code sign-in (you sign in in the browser) and stores the refresh token the same way,
     so the nightly job can get a fresh access token without you. The token renews itself each night it is used
     (Microsoft lets an unused one expire after about 90 days; the job then tells you to re-run this setup).
  3. With --install-task: registers a Windows Scheduled Task "InboxNightly" (runs 02:30 every night, runs as soon as
     possible if the PC was off, wakes the PC if allowed, only while you are logged on, no password stored by Windows).

  python nightly_setup.py                  (credentials only)
  python nightly_setup.py --install-task   (credentials, then register the nightly task)
  python nightly_setup.py --only-task      (just (re)register the task)
  python nightly_setup.py --forget         (delete the stored secrets and the task)
Nothing here changes any mailbox.
"""
import os as _cp_os
import sys as _cp_sys
_cp_sys.path.insert(0, _cp_os.path.dirname(_cp_os.path.abspath(__file__)))
from cleanup_paths import addr
import argparse
import ctypes
import ctypes.wintypes as wt
import getpass
import imaplib
import json
import os
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "InboxNightly")
SECRETS = os.path.join(DATA, "secrets.bin")
TASK = "InboxNightly"
GMAIL_USER, COMCAST_USER = addr('gmail'), addr('comcast')
CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"          # Microsoft Graph Command Line Tools (public client), as in m365_inbox_sweep.py
AUTH = "https://login.microsoftonline.com/organizations/oauth2/v2.0"
SCOPE = "https://graph.microsoft.com/Mail.ReadWrite offline_access"


# ------------------------------------------------------------------ DPAPI (Windows, current user)
class _Blob(ctypes.Structure):
    _fields_ = [("cbData", wt.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]


def _blob(b):
    buf = ctypes.create_string_buffer(b, len(b))
    return _Blob(len(b), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char))), buf


def protect(data: bytes) -> bytes:
    bi, _keep = _blob(data)
    bo = _Blob()
    if not ctypes.windll.crypt32.CryptProtectData(ctypes.byref(bi), "InboxNightly", None, None, None, 0, ctypes.byref(bo)):
        raise OSError("DPAPI protect failed")
    try:
        return ctypes.string_at(bo.pbData, bo.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(bo.pbData)


def unprotect(data: bytes) -> bytes:
    bi, _keep = _blob(data)
    bo = _Blob()
    if not ctypes.windll.crypt32.CryptUnprotectData(ctypes.byref(bi), None, None, None, None, 0, ctypes.byref(bo)):
        raise OSError("DPAPI unprotect failed (secrets were saved by a different Windows user or PC)")
    try:
        return ctypes.string_at(bo.pbData, bo.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(bo.pbData)


def load_secrets():
    if not os.path.exists(SECRETS):
        return {}
    with open(SECRETS, "rb") as f:
        return json.loads(unprotect(f.read()).decode("utf-8"))


def save_secrets(d):
    os.makedirs(DATA, exist_ok=True)
    tmp = SECRETS + ".tmp"
    with open(tmp, "wb") as f:
        f.write(protect(json.dumps(d).encode("utf-8")))
    os.replace(tmp, SECRETS)


# ------------------------------------------------------------------ Microsoft token helpers (also used by the nightly job)
def _post(url, form):
    import urllib.error
    import urllib.parse
    import urllib.request
    req = urllib.request.Request(url, data=urllib.parse.urlencode(form).encode(), method="POST",
                                 headers={"Content-Type": "application/x-www-form-urlencoded"})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            return json.loads(r.read())
    except urllib.error.HTTPError as e:
        body = e.read().decode("utf-8", "replace")
        try:
            d = json.loads(body)            # Microsoft answers "authorization_pending" as an HTTP 400 with a JSON body
            if isinstance(d, dict) and d.get("error"):
                return d
        except ValueError:
            pass
        return {"error": "http", "error_description": body[:300]}


def m365_refresh(secrets):
    """Return a fresh access token using the stored refresh token (and store the renewed refresh token). None on failure."""
    rt = secrets.get("m365_refresh")
    if not rt:
        return None
    tok = _post(AUTH + "/token", {"grant_type": "refresh_token", "client_id": CLIENT_ID, "refresh_token": rt, "scope": SCOPE})
    if "access_token" not in tok:
        return None
    if tok.get("refresh_token"):
        secrets["m365_refresh"] = tok["refresh_token"]
        save_secrets(secrets)
    return tok["access_token"]


def m365_device_signin():
    dc = _post(AUTH + "/devicecode", {"client_id": CLIENT_ID, "scope": SCOPE})
    if "device_code" not in dc:
        sys.exit(f"Could not start the Microsoft sign-in: {dc}")
    print("\n" + dc["message"] + "\n", flush=True)
    end = time.time() + int(dc.get("expires_in", 900))
    while time.time() < end:
        time.sleep(int(dc.get("interval", 5)))
        tok = _post(AUTH + "/token", {"grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                                      "client_id": CLIENT_ID, "device_code": dc["device_code"]})
        if "access_token" in tok:
            return tok
        if tok.get("error") not in ("authorization_pending", "slow_down"):
            sys.exit(f"Microsoft sign-in failed: {tok.get('error_description', tok)}")
    sys.exit("Microsoft sign-in timed out.")


# ------------------------------------------------------------------ setup steps
def test_imap(host, user, pw):
    try:
        m = imaplib.IMAP4_SSL(host, 993, timeout=60)
        m.login(user, pw)
        m.logout()
        return True
    except Exception as e:
        print(f"  Login failed: {e}")
        return False


def task_command():
    py = sys.executable.replace("python.exe", "pythonw.exe") if sys.executable.lower().endswith("python.exe") else sys.executable
    script = os.path.join(HERE, "nightly_inbox_cleanup.py")
    return py, f'"{script}" --apply'


def install_task():
    py, args = task_command()
    ps = f"""
$a = New-ScheduledTaskAction -Execute '{py}' -Argument '{args}' -WorkingDirectory '{HERE}'
$t = New-ScheduledTaskTrigger -Daily -At 2:30am
$s = New-ScheduledTaskSettingsSet -StartWhenAvailable -WakeToRun -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 3) -MultipleInstances IgnoreNew
$p = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive -RunLevel Limited
Register-ScheduledTask -TaskName '{TASK}' -Action $a -Trigger $t -Settings $s -Principal $p -Force | Out-Null
Get-ScheduledTask -TaskName '{TASK}' | Select-Object TaskName, State | Format-Table -HideTableHeaders
"""
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True)
    print(r.stdout.strip() or r.stderr.strip())
    if r.returncode:
        sys.exit("Could not register the task (see the message above).")
    print(f"Task '{TASK}' registered: every night at 02:30 (or at the next opportunity if the PC was off).")


def forget():
    if os.path.exists(SECRETS):
        os.remove(SECRETS)
        print("Stored secrets deleted.")
    subprocess.run(["powershell", "-NoProfile", "-Command", f"Unregister-ScheduledTask -TaskName '{TASK}' -Confirm:$false -ErrorAction SilentlyContinue"])
    print(f"Task '{TASK}' removed (if it existed).")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--install-task", action="store_true")
    ap.add_argument("--only-task", action="store_true")
    ap.add_argument("--forget", action="store_true")
    a = ap.parse_args()
    if a.forget:
        return forget()
    if a.only_task:
        return install_task()

    sec = load_secrets()
    print("Gmail needs an APP PASSWORD (Google Account > Security > App passwords), not your normal password.")
    pw = getpass.getpass(f"Gmail app password for {GMAIL_USER} (hidden; Enter to keep the stored one): ").strip().replace(" ", "")
    if pw:
        if not test_imap("imap.gmail.com", GMAIL_USER, pw):
            sys.exit("Gmail login failed; nothing saved.")
        sec["gmail"] = pw
        save_secrets(sec)
        print("  Gmail login OK (saved).")
    pw = getpass.getpass(f"Comcast password for {COMCAST_USER} (hidden; Enter to keep the stored one): ").strip()
    if pw:
        if not test_imap("imap.comcast.net", COMCAST_USER, pw):
            sys.exit("Comcast login failed; nothing more saved.")
        sec["comcast"] = pw
        save_secrets(sec)
        print("  Comcast login OK (saved).")
    if input("Sign in to Microsoft 365 now (needed once, and again if it ever expires)? [Y/n] ").strip().lower() != "n":
        tok = m365_device_signin()
        if not tok.get("refresh_token"):
            sys.exit("Microsoft did not return a refresh token (offline_access was not granted). The nightly job cannot do M365.")
        sec["m365_refresh"] = tok["refresh_token"]
        print("  Microsoft 365 sign-in OK.")
    save_secrets(sec)
    print(f"\nSaved (encrypted for this Windows user): {SECRETS}   Stored: {', '.join(k for k in ('gmail', 'comcast', 'm365_refresh') if k in sec)}")
    if a.install_task:
        install_task()
    else:
        print("Next: test with  python nightly_inbox_cleanup.py   (dry run), then  python nightly_setup.py --only-task  to schedule it.")


if __name__ == "__main__":
    main()
