#!/usr/bin/env python3
"""
m365_inbox_sweep.py - move Microsoft 365 Inbox mail older than N days (default 7) into the Archive folder,
EXCEPT flagged mail. Talks to the live mailbox through Microsoft Graph (not Outlook's local cache, which can be stale).

Nothing is deleted. Dry run by default (counts only). Add --apply, then type the phrase it shows.

Sign-in: YOU sign in. The script prints a short code and a Microsoft web address; open it in a browser,
enter the code and sign in as <work address>, and approve "Read and write your mail".
The script never sees your password.

  python m365_inbox_sweep.py
  python m365_inbox_sweep.py --apply
Options: --days 7   --out {M365_SWEEP}
Pinned messages: Graph does not expose Outlook's "pinned" marker, so pinned-but-unflagged mail WOULD be moved.
Flag anything you want to keep first.
"""
import os as _cp_os
import sys as _cp_sys
_cp_sys.path.insert(0, _cp_os.path.dirname(_cp_os.path.abspath(__file__)))
from cleanup_paths import M365_SWEEP
import argparse
import csv
import datetime as dt
import json
import os
import sys
import time
import urllib.error
import urllib.parse
import urllib.request

CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"   # Microsoft Graph Command Line Tools (public client)
TENANT = "organizations"
SCOPE = "https://graph.microsoft.com/Mail.ReadWrite offline_access"
GRAPH = "https://graph.microsoft.com/v1.0"


def http(method, url, token=None, data=None, form=False, tries=6):
    headers = {}
    body = None
    if token:
        headers["Authorization"] = "Bearer " + token
    if data is not None:
        if form:
            body = urllib.parse.urlencode(data).encode()
            headers["Content-Type"] = "application/x-www-form-urlencoded"
        else:
            body = json.dumps(data).encode()
            headers["Content-Type"] = "application/json"
    for attempt in range(tries):
        req = urllib.request.Request(url, data=body, headers=headers, method=method)
        try:
            with urllib.request.urlopen(req, timeout=120) as r:
                return json.loads(r.read() or b"{}")
        except urllib.error.HTTPError as e:
            txt = e.read().decode("utf-8", "replace")
            if e.code in (429, 503, 504) and attempt < tries - 1:
                time.sleep(int(e.headers.get("Retry-After", "5")) + attempt)
                continue
            raise RuntimeError(f"HTTP {e.code}: {txt[:400]}")
        except (urllib.error.URLError, TimeoutError):
            if attempt < tries - 1:
                time.sleep(3 + attempt)
                continue
            raise


def sign_in():
    base = f"https://login.microsoftonline.com/{TENANT}/oauth2/v2.0"
    dc = http("POST", base + "/devicecode", data={"client_id": CLIENT_ID, "scope": SCOPE}, form=True)
    print("\n" + dc["message"] + "\n", flush=True)
    end = time.time() + int(dc.get("expires_in", 900))
    while time.time() < end:
        time.sleep(int(dc.get("interval", 5)))
        try:
            tok = http("POST", base + "/token", form=True, data={
                "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                "client_id": CLIENT_ID, "device_code": dc["device_code"]})
            return tok["access_token"]
        except RuntimeError as e:
            if "authorization_pending" in str(e) or "slow_down" in str(e):
                continue
            sys.exit(f"Sign-in failed: {e}")
    sys.exit("Sign-in timed out.")


def whoami(token):
    """Read the signed-in account and granted permissions from the access token itself (no Graph call, no extra permission)."""
    import base64
    try:
        p = token.split(".")[1]
        p += "=" * (-len(p) % 4)
        c = json.loads(base64.urlsafe_b64decode(p))
        who = c.get("upn") or c.get("preferred_username") or c.get("unique_name") or c.get("email") or "(unknown account)"
        return who, c.get("scp", "")
    except Exception:
        return "(unknown account)", ""


def announce(token):
    who, scp = whoami(token)
    print("Signed in as:", who)
    if scp and "Mail.ReadWrite" not in scp.split():
        print(f"WARNING: the token does not include Mail.ReadWrite (granted: {scp}). Moves will fail; sign in again and approve mail access.")


def list_old(token, cutoff_iso):
    flt = f"receivedDateTime lt {cutoff_iso} and flag/flagStatus eq 'notFlagged'"
    url = (f"{GRAPH}/me/mailFolders/inbox/messages?$filter={urllib.parse.quote(flt)}"
           f"&$select=id,subject,receivedDateTime,from&$top=100&$orderby=receivedDateTime%20desc")
    out = []
    while url:
        d = http("GET", url, token)
        out.extend(d.get("value", []))
        url = d.get("@odata.nextLink")
        if len(out) % 1000 < 100:
            print(f"  listed {len(out)} ...", flush=True)
    return out


def count_inbox(token):
    d = http("GET", f"{GRAPH}/me/mailFolders/inbox?$select=totalItemCount", token)
    fl = http("GET", f"{GRAPH}/me/mailFolders/inbox/messages?$filter={urllib.parse.quote(chr(102) + 'lag/flagStatus ne ' + chr(39) + 'notFlagged' + chr(39))}&$select=id&$top=100", token)
    return d.get("totalItemCount", 0), len(fl.get("value", [])), bool(fl.get("@odata.nextLink"))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--days", type=int, default=7)
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--out", default=str(M365_SWEEP))
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)

    token = sign_in()
    announce(token)
    cutoff = dt.datetime.now(dt.timezone.utc) - dt.timedelta(days=a.days)
    cutoff_iso = cutoff.strftime("%Y-%m-%dT%H:%M:%SZ")

    total, flagged, more = count_inbox(token)
    print(f"\nInbox: {total} messages; flagged: {flagged}{'+' if more else ''} (always kept).")
    msgs = list_old(token, cutoff_iso)
    n = len(msgs)
    print(f"{n} unflagged messages received before {cutoff:%Y-%m-%d %H:%M} UTC will be moved to Archive.")
    print(f"About {total - n} stay in the Inbox.")
    plan = os.path.join(a.out, f"sweep_plan_{time.strftime('%H%M%S')}.csv")
    with open(plan, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["received", "from", "subject", "id"])
        for m in msgs:
            w.writerow([m.get("receivedDateTime"), (m.get("from") or {}).get("emailAddress", {}).get("address", ""),
                        (m.get("subject") or "")[:150], m["id"]])
    print("Plan written to", plan)
    if not a.apply:
        print("\nDRY RUN. Nothing was changed. Add --apply to move them.")
        return
    if not n:
        return
    phrase = f"SWEEP {n}"
    if input(f"\nType exactly '{phrase}' to continue, anything else cancels: ").strip() != phrase:
        print("Cancelled. Nothing was changed.")
        return

    log = os.path.join(a.out, "moved_log.csv")
    done = failed = 0
    with open(log, "a", newline="", encoding="utf-8-sig") as lf:
        lw = csv.writer(lf)
        for i in range(0, n, 20):
            chunk = msgs[i:i + 20]
            reqs = [{"id": str(k), "method": "POST", "url": f"/me/messages/{m['id']}/move",
                     "headers": {"Content-Type": "application/json"}, "body": {"destinationId": "archive"}}
                    for k, m in enumerate(chunk)]
            res = http("POST", GRAPH + "/$batch", token, data={"requests": reqs})
            for r in res.get("responses", []):
                m = chunk[int(r["id"])]
                if 200 <= r.get("status", 0) < 300:
                    done += 1
                    lw.writerow([time.strftime("%Y-%m-%dT%H:%M:%S"), m.get("receivedDateTime"),
                                 (m.get("from") or {}).get("emailAddress", {}).get("address", ""), (m.get("subject") or "")[:150]])
                else:
                    failed += 1
            if (i // 20) % 25 == 24:
                print(f"  {done}/{n}  failed {failed}", flush=True)
                lf.flush()
    print(f"\nMoved {done} messages to Archive. Failed: {failed}. Nothing was deleted. Log: {log}")


if __name__ == "__main__":
    main()
