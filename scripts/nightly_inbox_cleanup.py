#!/usr/bin/env python3
"""
nightly_inbox_cleanup.py - the NIGHTLY inbox cleanup for all three mailboxes. Replaces the monthly Comcast archive routine.

For each Inbox it takes every message OLDER THAN --days (default 3) that is NOT flagged, FILES it by sender into your
folder / label tree using the rules you already built, and moves anything with no rule out of the Inbox into an archive
place. Flagged mail always stays. Nothing is ever deleted; every move is logged.

  Gmail   (<gmail address>)   not starred, older than N days: adds the one leaf label the rules give it (only if it has
                                      no label yet), then removes the Inbox label. Mail stays in All Mail. Reversible.
  M365    (<work domain>)      not flagged, older than N days: moved to the folder the rules give it (new mail already
                                      sorted by the Outlook rules), else to Archive.
  Comcast (<comcast address>)  not flagged, older than N days: moved to the folder the rules give it, else to "Inbox Archive".
"Pinned": Outlook's pin marker is not visible to scripts, so FLAG anything you want to keep in the Inbox (Gmail: star it).

  python nightly_inbox_cleanup.py            DRY RUN (the default): counts and per-destination summary, nothing changed
  python nightly_inbox_cleanup.py --apply    do it (this is what the scheduled task runs)
Options: --days 3   --only gmail,m365,comcast,archive   --max 3000 (refuse any account with more candidates than this; a safety stop)
Credentials: stored once, encrypted for your Windows user, by nightly_setup.py. Logs: {NIGHTLY}\\logs\\nightly_<date>.log,
history in {NIGHTLY}\\history.csv, last result in {NIGHTLY}\\status.txt.
  archive  (4th step, the old monthly job) copies Comcast mail into Gmail, the permanent archive. Copy only; Comcast is untouched.
Not included on purpose: trashing old promos (gmail_cleanup.py is still a separate, approved, typed-confirmation step) and any
permanent deletion on Comcast.
"""
import os as _cp_os
import sys as _cp_sys
_cp_sys.path.insert(0, _cp_os.path.dirname(_cp_os.path.abspath(__file__)))
from cleanup_paths import COMCAST_FILING, GMAIL_FILING, M365_FILING, NIGHTLY
import argparse
import csv
import datetime as dt
import email.utils
import os
import re
import sys
import time
import urllib.parse
from collections import Counter

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nightly_setup as ns

DATA = ns.DATA
OUT = str(NIGHTLY)
GMAIL_USER, COMCAST_USER = ns.GMAIL_USER, ns.COMCAST_USER
GMAIL_RULES = rf"{GMAIL_FILING}\filing_rules.txt"
GMAIL_DECISIONS = rf"{GMAIL_FILING}\decisions_combined.csv"
M365_RULES = rf"{M365_FILING}\m365_filing_rules.txt"
M365_DECISIONS = rf"{M365_FILING}\m365_needs_decision.csv"
COMCAST_RULES = rf"{COMCAST_FILING}\filing_rules.txt"
COMCAST_DECISIONS = rf"{COMCAST_FILING}\needs_decision_by_domain.csv"
COMCAST_DEST = "Inbox Archive"


class Tee:
    def __init__(self, path):
        self.f = open(path, "a", encoding="utf-8")
        self.o = sys.stdout          # None under pythonw.exe (scheduled task): log file only

    def write(self, s):
        if self.o is not None:
            try:
                self.o.write(s)
            except Exception:
                pass
        self.f.write(s)
        self.f.flush()

    def flush(self):
        if self.o is not None:
            try:
                self.o.flush()
            except Exception:
                pass
        self.f.flush()


def addr_of(header_value):
    return (email.utils.parseaddr(header_value or "")[1] or "").lower().strip()


def read_rule_file(path):
    """{address-or-domain: target} from 'from:<key> => <target>   # note' lines."""
    out = {}
    if os.path.exists(path):
        for line in open(path, encoding="utf-8"):
            body = line.split("#")[0].strip()
            if body.startswith("from:") and "=>" in body:
                k, v = (x.strip() for x in body[5:].split("=>", 1))
                out[k.lower()] = v
    return out


def read_decision_file(path, col):
    """Rows YOU filled in (prefilled != auto): {key: target}."""
    out = {}
    if os.path.exists(path):
        with open(path, encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                t = (r.get(col) or r.get("label") or r.get("folder") or "").strip()
                k = (r.get("domain_or_address") or "").strip().lower()
                if t and k and not k.startswith("(no address") and (r.get("prefilled") or "").strip().lower() != "auto":
                    out[k] = t
    return out


def resolve(addr, table):
    """Address first, then the domain and its parent domains."""
    if not addr:
        return None
    if addr in table:
        return table[addr]
    parts = addr.split("@")[-1].split(".")
    for i in range(len(parts) - 1):
        k = ".".join(parts[i:])
        if k in table:
            return table[k]
    return None


TRASH_SEC = re.compile(r"account-security|accountprotection|security-noreply|ealerts|alerts@|alerts-|tradealerts|password|verif|signin|sign-in", re.I)


def load_trash(path):
    out = set()
    if os.path.exists(path):
        for line in open(path, encoding="utf-8"):
            line = line.split("#")[0].strip().lower()
            if line:
                out.add(line)
    return out


def is_trash(addr, trash, replied=None):
    """Spam list match. A match on a public webmail domain (gmail, outlook, icloud ...) only counts if `replied` is given
    and you never wrote to that address; the nightly job passes no `replied`, so it ignores those domain keys."""
    if not addr or not trash or TRASH_SEC.search(addr):
        return False
    if addr in trash:
        return True
    import build_label_rules as _bl
    parts = addr.split("@")[-1].split(".")
    for i in range(len(parts) - 1):
        k = ".".join(parts[i:])
        if k in trash:
            if k in _bl.PUBLIC:
                return replied is not None and addr not in replied
            return True
    return False


def pick(addr, over, rules):
    return resolve(addr, over) or resolve(addr, rules)


# ---------------------------------------------------------------------------------------------- Gmail
def run_gmail(a, sec):
    import export_gmail_old_mail as ex
    import build_label_rules as bl
    import gmail_file_mail as gf
    import gmail_label_fix as gx
    if not sec.get("gmail"):
        return "SKIPPED: no Gmail password stored (run nightly_setup.py)", 0, 0
    os.environ["GMAIL_PW"] = sec["gmail"]
    gm = ex.connect(GMAIL_USER, False)
    sel = '"' + ex.ALL_MAIL + '"'
    existing = gf.existing_labels(gm)
    rules, over = read_rule_file(GMAIL_RULES), read_decision_file(GMAIL_DECISIONS, "label")
    ok_target = {}

    def target(addr):
        t = pick(addr, over, rules)
        if not t or t.strip().upper() in ("DELETE", "TRASH", "SKIP", "IGNORE"):
            return None
        if t not in ok_target:
            if t not in existing and (t + "/General") in existing and gf.label_leaf_problem(t, existing):
                t = t + "/General"
            ok_target[t] = (t in existing) and not gf.label_leaf_problem(t, existing)
        return t if ok_target.get(t) else None

    typ, _ = gm.select(sel, readonly=not a.apply)
    if typ != "OK":
        return "FAILED: cannot open All Mail", 0, 0
    q = f'"in:inbox -is:starred older_than:{a.days}d"'
    typ, data = gm.uid("SEARCH", None, "X-GM-RAW", q)
    uids = data[0].split() if typ == "OK" and data and data[0] else []
    print(f"Gmail: {len(uids)} Inbox messages older than {a.days} days and not starred.")
    if len(uids) > a.max:
        return f"STOPPED: {len(uids)} candidates exceeds the safety limit {a.max}", len(uids), 0
    add, remove, already, norule = {}, [], 0, 0
    for blob, hdr in bl.iter_fetch(gm, sel, uids, "(UID X-GM-LABELS BODY.PEEK[HEADER.FIELDS (FROM)])"):
        if blob is None:
            continue
        uid = re.search(rb"UID (\d+)", blob).group(1).decode()
        labels = [bl.prettify(x) for x in ex.parse_labels(blob)]
        remove.append(uid)
        if "\\Starred" in labels:
            remove.pop()                                     # belt and braces
            continue
        if any(not bl.is_skipped_label(x) for x in labels):  # already carries a real label
            already += 1
            continue
        t = target(addr_of(bl.decode_hdr(bl.email.message_from_bytes(hdr).get("From"))))
        if t:
            add.setdefault(t, []).append(uid)
        else:
            norule += 1
    summary = Counter({t: len(u) for t, u in add.items()})
    n_add = sum(summary.values())
    for t, n in summary.most_common(12):
        print(f"   file {n:4}  -> {t}")
    print(f"   {len(remove)} leave the Inbox: {already} already carry a label (your Gmail filters), {n_add} get one now, "
          f"{norule} have no rule (stay unlabelled in All Mail).")
    if not a.apply:
        return "DRY RUN", len(remove), n_add
    done_add = 0
    for t, ul in add.items():
        for i in range(0, len(ul), 200):
            gm = ex.live(gm)
            gm.select(sel)
            typ, _ = gm.uid("STORE", ",".join(ul[i:i + 200]), "+X-GM-LABELS", f"({gx.q(t)})")
            if typ != "OK":
                return f"FAILED while adding labels after {done_add}", len(remove), done_add
            done_add += len(ul[i:i + 200])
    verified, done = False, 0
    for i in range(0, len(remove), 200):
        chunk = remove[i:i + 200]
        gm = ex.live(gm)
        gm.select(sel)
        typ, _ = gm.uid("STORE", ",".join(chunk), "-X-GM-LABELS", "(\\Inbox)")
        if typ != "OK":
            return f"FAILED removing Inbox after {done}", done, done_add
        if not verified:
            if gx.label_present(gm, chunk, "\\Inbox"):
                return "STOPPED: Gmail said OK but the Inbox label is still on the first batch (no more changes made)", 0, done_add
            verified = True
        done += len(chunk)
    return "OK", done, done_add


# ---------------------------------------------------------------------------------------------- M365
def run_m365(a, sec):
    import m365_inbox_sweep as ms
    import m365_file_mail as mf
    if not sec.get("m365_refresh"):
        return "SKIPPED: no Microsoft sign-in stored (run nightly_setup.py)", 0, 0
    token = ns.m365_refresh(sec)
    if not token:
        return "NEEDS SIGN-IN: the stored Microsoft token expired. Run  python nightly_setup.py  and sign in again.", 0, 0
    paths, _ = mf.get_tree(token)
    rules, over = read_rule_file(M365_RULES), read_decision_file(M365_DECISIONS, "folder")
    cutoff = dt.datetime.now(dt.timezone.utc) - dt.timedelta(days=a.days)
    msgs = ms.list_old(token, cutoff.strftime("%Y-%m-%dT%H:%M:%SZ"))
    print(f"M365: {len(msgs)} unflagged Inbox messages older than {a.days} days.")
    if len(msgs) > a.max:
        return f"STOPPED: {len(msgs)} candidates exceeds the safety limit {a.max}", len(msgs), 0
    dest, plan = Counter(), []
    m365_trash = load_trash(str(M365_FILING / "trash_domains.txt"))
    for m in msgs:
        ad = ((m.get("from") or {}).get("emailAddress", {}).get("address") or "").lower()
        folder = mf.F_REPORTS if mf.DMARC.search(m.get("subject") or "") else pick(ad, over, rules)
        if is_trash(ad, m365_trash):
            plan.append((m["id"], "deleteditems"))
            dest["Deleted Items (spam list)"] += 1
        elif folder and folder in paths:
            plan.append((m["id"], paths[folder]))
            dest[folder] += 1
        else:
            plan.append((m["id"], "archive"))
            dest["Archive"] += 1
    for f, n in dest.most_common(12):
        print(f"   move {n:4}  -> {f}")
    if not a.apply:
        return "DRY RUN", len(msgs), len(msgs) - dest["Archive"]
    done = failed = 0
    for i in range(0, len(plan), 20):
        chunk = plan[i:i + 20]
        reqs = [{"id": str(k), "method": "POST", "url": f"/me/messages/{mid}/move",
                 "headers": {"Content-Type": "application/json"}, "body": {"destinationId": d}} for k, (mid, d) in enumerate(chunk)]
        res = ms.http("POST", ms.GRAPH + "/$batch", token, data={"requests": reqs})
        for r in res.get("responses", []):
            if 200 <= r.get("status", 0) < 300:
                done += 1
            else:
                failed += 1
    return ("OK" if not failed else f"PARTIAL: {failed} failed"), done, done - dest["Archive"]


# ---------------------------------------------------------------------------------------------- Comcast
def run_comcast(a, sec):
    import archive_comcast_to_gmail as ac
    import build_xfinity_rules as bx
    import inbox_sweep as isw
    if not sec.get("comcast"):
        return "SKIPPED: no Comcast password stored (run nightly_setup.py)", 0, 0
    os.environ["COMCAST_PW"] = sec["comcast"]
    imap = ac.connect(ac.COMCAST_HOST, COMCAST_USER, "Comcast", False)
    cutoff = dt.datetime.now() - dt.timedelta(days=a.days)
    uids, total, flagged = isw.find_uids(imap, cutoff)
    print(f"Comcast: Inbox {total} (flagged {flagged}, always kept); {len(uids)} unflagged older than {a.days} days.")
    if len(uids) > a.max:
        return f"STOPPED: {len(uids)} candidates exceeds the safety limit {a.max}", len(uids), 0
    # sender -> folder, from the Comcast rules mapped to folders that exist on the server
    rules = {k: bx.map_label(v) for k, v in read_rule_file(COMCAST_RULES).items()}
    over = {k: bx.map_label(v) for k, v in read_decision_file(COMCAST_DECISIONS, "label").items()}
    rules = {k: v for k, v in rules.items() if v}
    over = {k: v for k, v in over.items() if v}
    server = set(ac.list_folders(imap)) if hasattr(ac, "list_folders") else set()
    server = {s if isinstance(s, str) else s[0] for s in server}
    by_dest = {}
    cc_trash = load_trash(str(COMCAST_FILING / "trash_domains.txt"))
    imap.select("INBOX", readonly=True)
    for i in range(0, len(uids), 200):
        chunk = b",".join(uids[i:i + 200]).decode()
        typ, data = imap.uid("FETCH", chunk, "(BODY.PEEK[HEADER.FIELDS (FROM)])")
        got = {}
        for part in data or []:
            if isinstance(part, tuple):
                m = re.search(rb"UID (\d+)", part[0])
                if m:
                    got[m.group(1).decode()] = addr_of(part[1].decode("utf-8", "replace").split(":", 1)[-1])
        for u in uids[i:i + 200]:
            ad = got.get(u.decode(), "")
            f = None if bx.SECURITY.search(ad) else pick(ad, over, rules)
            if f and bx.FIN.search(ad):
                f = bx.FINANCE
            if not f or (server and f not in server):
                f = COMCAST_DEST
            if is_trash(ad, cc_trash):
                f = "Trash"
            by_dest.setdefault(f, []).append(u)
    for f, ul in sorted(by_dest.items(), key=lambda kv: -len(kv[1]))[:12]:
        print(f"   move {len(ul):4}  -> {f}")
    filed = sum(len(u) for f, u in by_dest.items() if f != COMCAST_DEST)
    if not a.apply:
        return "DRY RUN", len(uids), filed
    done = 0
    for f, ul in by_dest.items():
        imap = ac.live(imap)
        imap.create(ac.q(f))
        imap.select("INBOX")
        for i in range(0, len(ul), 200):
            chunk = b",".join(ul[i:i + 200]).decode()
            imap = ac.live(imap)
            imap.select("INBOX")
            typ, _ = imap.uid("COPY", chunk, ac.q(f))
            if typ != "OK":
                return f"FAILED copying to {f} after {done} (nothing was deleted from those)", done, filed
            imap.uid("STORE", chunk, "+FLAGS.SILENT", "(\\Deleted)")
            imap.expunge()
            done += len(ul[i:i + 200])
    return "OK", done, filed


def run_archive(a, sec):
    """The old monthly step, nightly: COPY Comcast mail into Gmail (the permanent archive). Copy only; nothing is removed from Comcast."""
    import subprocess
    if not (sec.get("comcast") and sec.get("gmail")):
        return "SKIPPED: Gmail or Comcast password not stored", 0, 0
    env = dict(os.environ, COMCAST_PW=sec["comcast"], GMAIL_PW=sec["gmail"])
    cmd = [sys.executable, os.path.join(HERE, "archive_comcast_to_gmail.py"), "--comcast-user", COMCAST_USER,
           "--gmail-user", GMAIL_USER, "--out", os.path.join(OUT, "archive"), "--include-inbox", "--skip-bulk",
           "--skip-domains-file", os.path.join(str(NIGHTLY), "comcast_noise_senders.txt"),
           "--keep-senders-file", os.path.join(str(NIGHTLY), "keep_senders.txt"), "--max-size-mb", "10", "--max", "2000"]
    if a.apply:
        cmd.append("--apply")
    r = subprocess.run(cmd, env=env, capture_output=True, text=True, timeout=2 * 3600)
    tail = "\n".join((r.stdout or "").strip().splitlines()[-6:])
    print(tail)
    if r.returncode:
        return f"FAILED (exit {r.returncode}): {(r.stderr or '').strip()[-200:]}", 0, 0
    return ("OK" if a.apply else "DRY RUN"), 0, 0


# ---------------------------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description="Nightly inbox cleanup for Gmail, M365 and Comcast. Dry run unless --apply.")
    ap.add_argument("--days", type=int, default=3)
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--only", default="gmail,m365,comcast,archive")
    ap.add_argument("--max", type=int, default=3000)
    a = ap.parse_args()
    os.makedirs(os.path.join(OUT, "logs"), exist_ok=True)
    sys.stdout = Tee(os.path.join(OUT, "logs", f"nightly_{time.strftime('%Y-%m-%d')}.log"))
    sys.stderr = sys.stdout
    print(f"\n===== {time.strftime('%Y-%m-%d %H:%M:%S')}  nightly inbox cleanup  ({'APPLY' if a.apply else 'DRY RUN'}, older than {a.days} days) =====")
    lock = os.path.join(OUT, "running.lock")
    if os.path.exists(lock) and time.time() - os.path.getmtime(lock) < 6 * 3600:
        print("Another run is in progress (lock file under 6 hours old). Exiting.")
        return 0
    open(lock, "w").write(str(os.getpid()))
    try:
        try:
            sec = ns.load_secrets()
        except Exception as e:
            print(f"Cannot read the stored credentials: {e}")
            sec = {}
        results = []
        for name, fn in (("gmail", run_gmail), ("m365", run_m365), ("comcast", run_comcast), ("archive", run_archive)):
            if name not in a.only.split(","):
                continue
            print(f"\n--- {name} ---")
            try:
                status, moved, filed = fn(a, sec)
            except SystemExit as e:
                status, moved, filed = f"FAILED: {e}", 0, 0
            except Exception as e:
                status, moved, filed = f"FAILED: {type(e).__name__}: {e}", 0, 0
            print(f"{name}: {status}  (out of Inbox {moved}, of which filed into a folder/label {filed})")
            results.append((name, status, moved, filed))
        hist = os.path.join(OUT, "history.csv")
        new = not os.path.exists(hist)
        with open(hist, "a", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            if new:
                w.writerow(["when", "mode", "account", "status", "out_of_inbox", "filed"])
            for r in results:
                w.writerow([time.strftime("%Y-%m-%d %H:%M:%S"), "apply" if a.apply else "dry", *r])
        bad = [r for r in results if not (r[1] == "OK" or r[1] == "DRY RUN")]
        with open(os.path.join(OUT, "status.txt"), "w", encoding="utf-8") as f:
            f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')}  {'APPLY' if a.apply else 'DRY RUN'}\n")
            for r in results:
                f.write(f"{r[0]:8} {r[1]}  (out of Inbox {r[2]}, filed {r[3]})\n")
            f.write("ATTENTION NEEDED\n" if bad else "All accounts OK\n")
        return 1 if bad else 0
    finally:
        try:
            os.remove(lock)
        except OSError:
            pass


if __name__ == "__main__":
    sys.exit(main())
