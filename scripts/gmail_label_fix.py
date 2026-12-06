#!/usr/bin/env python3
"""
gmail_label_fix.py - removes Gmail labels the RELIABLE way. Dry run by default (counts only).

Why this exists: gmail_label_tidy.py and inbox_sweep.py removed labels by running  STORE -X-GM-LABELS  while the very
label being removed was the selected IMAP folder. Gmail answers OK but does NOT remove the label in that case (adding
labels works; removing does not). This script removes labels while All Mail is selected, using All Mail UIDs, and it
CHECKS the first batch of every label by re-reading it: if the label is still there it stops and changes nothing more.

Two jobs (choose either or both):
  --strip-parents       remove a parent label (e.g. "6-Job Search") from every message that also carries one of its
                        sub-labels, so mail lives only at the lowest label. Messages keep their sub-label(s).
  --sweep-inbox DAYS    remove the Inbox label from messages older than DAYS that are not starred. The mail stays in
                        All Mail and keeps its other labels. (Starred = pinned/flagged: always kept in the Inbox.)
Nothing is ever deleted. Every change is logged in fix_log.csv (uid, label removed); re-adding that label undoes it.

  python gmail_label_fix.py --gmail-user you@gmail.com --out {GMAIL_TIDY} --strip-parents --sweep-inbox 7         (dry run)
  ... add --apply and type the phrase it shows.
Options: --skip-comcast-mirror  (leave the Comcast Mail (legacy) tree alone)   --visible
"""
import argparse
import csv
import datetime as dt
import imaplib
import os
import re
import sys
import time
from collections import Counter, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import export_gmail_old_mail as ex
import build_label_rules as bl
from restore_gmail_export import utf7_encode

imaplib._MAXLINE = 100_000_000
COMCAST_MIRROR = "9-Archive & System/5-Legacy Archives/Comcast Mail (legacy)"


def q(name):
    return '"' + utf7_encode(name).replace("\\", "\\\\").replace('"', '\\"') + '"'


def label_token(label):
    return label if label.startswith("\\") else q(label)


def parent_set(names):
    out = set()
    for n in names:
        parts = n.split("/")
        for i in range(1, len(parts)):
            p = "/".join(parts[:i])
            if p in names:
                out.add(p)
    return out


def compute_plan(records, names, strip, sweep_cutoff, skip_mirror):
    """records: iterable of (uid, when(datetime or None), labels list). Returns {label_to_remove: [uids]}."""
    parents = parent_set(set(names))
    if skip_mirror:
        parents = {p for p in parents if not p.startswith(COMCAST_MIRROR)}
    plan = defaultdict(list)
    for uid, when, labels in records:
        labs = set(labels)
        if strip:
            for p in labs & parents:
                if any(o.startswith(p + "/") for o in labs):
                    plan[p].append(uid)
        if sweep_cutoff and "\\Inbox" in labs and "\\Starred" not in labs and when and when < sweep_cutoff:
            plan["\\Inbox"].append(uid)
    return plan


def list_names(gm):
    typ, data = gm.list()
    out = set()
    for line in data or []:
        if isinstance(line, bytes):
            m = re.match(rb'\((.*?)\) "(.*?)" (.*)$', line)
            if m and b"\\Noselect" not in m.group(1):
                raw = m.group(3).decode("utf-8", "replace").strip().strip('"')
                out.add(ex.utf7_decode(raw))
    return out


def label_present(gm, uids, label):
    """True if any of these All Mail UIDs still carries the label."""
    typ, res = gm.uid("FETCH", ",".join(uids), "(UID X-GM-LABELS)")
    for part in res or []:
        blob = part if isinstance(part, bytes) else (part[0] if isinstance(part, tuple) else b"")
        if b"UID" in blob and label in [bl.prettify(x) for x in ex.parse_labels(blob)]:
            return True
    return False


def main():
    ap = argparse.ArgumentParser(description="Remove Gmail labels reliably. Dry run by default.")
    ap.add_argument("--gmail-user", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--strip-parents", action="store_true")
    ap.add_argument("--sweep-inbox", type=int, metavar="DAYS")
    ap.add_argument("--skip-comcast-mirror", action="store_true")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--visible", action="store_true")
    a = ap.parse_args()
    if not a.strip_parents and not a.sweep_inbox:
        sys.exit("Choose --strip-parents and/or --sweep-inbox DAYS.")
    os.makedirs(a.out, exist_ok=True)

    gm = ex.connect(a.gmail_user, a.visible)
    names = list_names(gm)
    sel = '"' + ex.ALL_MAIL + '"'
    typ, _ = gm.select(sel, readonly=not a.apply)
    if typ != "OK":
        sys.exit("Cannot open All Mail.")
    typ, data = gm.uid("SEARCH", None, "ALL")
    uids = data[0].split() if typ == "OK" and data and data[0] else []
    print(f"All Mail: {len(uids)} messages. Reading labels ...", flush=True)
    recs = []
    for blob, hdr in bl.iter_fetch(gm, sel, uids, "(UID INTERNALDATE X-GM-LABELS)"):
        if blob is None:
            if (hdr[0] // bl.BATCH) % 40 == 0:
                print(f"  {min(hdr[0], len(uids))}/{len(uids)}", flush=True)
            continue
        m = re.search(rb"UID (\d+)", blob)
        recs.append((m.group(1).decode(), ex.when_of(blob), [bl.prettify(x) for x in ex.parse_labels(blob)]))
    cutoff = dt.datetime.now() - dt.timedelta(days=a.sweep_inbox) if a.sweep_inbox else None
    plan = compute_plan(recs, names, a.strip_parents, cutoff, a.skip_comcast_mirror)
    total = sum(len(v) for v in plan.values())
    print("\nLabel removals planned (message count):")
    for lab, u in sorted(plan.items(), key=lambda kv: -len(kv[1])):
        print(f"  {len(u):7}  remove '{lab}'")
    if not a.apply:
        print(f"\nDRY RUN: {total} label removals. Nothing was changed. Add --apply to do it.")
        return
    if not total:
        print("Nothing to do.")
        return
    phrase = f"FIX {total}"
    if input(f"\nType exactly '{phrase}' to continue, anything else cancels: ").strip() != phrase:
        print("Cancelled. Nothing was changed.")
        return
    log = os.path.join(a.out, "fix_log.csv")
    done = 0
    with open(log, "a", newline="", encoding="utf-8-sig") as lf:
        lw = csv.writer(lf)
        for lab, ulist in sorted(plan.items(), key=lambda kv: -len(kv[1])):
            tok = label_token(lab)
            verified = False
            for i in range(0, len(ulist), 200):
                chunk = ulist[i:i + 200]
                for attempt in range(4):
                    try:
                        gm = ex.live(gm, force=(attempt > 0))
                        if attempt > 0:
                            gm.select(sel)
                        typ, _ = gm.uid("STORE", ",".join(chunk), "-X-GM-LABELS", f"({tok})")
                        break
                    except (imaplib.IMAP4.abort, OSError):
                        time.sleep(3)
                else:
                    sys.exit(f"Repeated connection errors after {done} removals. Re-run; finished ones are skipped.")
                if typ != "OK":
                    sys.exit(f"STORE failed for '{lab}' after {done} removals. Stopped.")
                if not verified:
                    if label_present(gm, chunk, lab):
                        sys.exit(f"STOPPED: Gmail reported OK but '{lab}' is still on the first batch. No more changes made. "
                                 "Tell Claude; a different removal method is needed.")
                    verified = True
                for u in chunk:
                    lw.writerow([time.strftime("%Y-%m-%dT%H:%M:%S"), u, lab])
                done += len(chunk)
            print(f"  removed '{lab}' from {len(ulist)} messages ({done}/{total})", flush=True)
    print(f"\nDone: {done} label removals. Nothing deleted. Log: {log}")
    for lab in sorted(plan):
        if lab.startswith("\\"):
            continue
        typ, d = gm.status(q(lab), "(MESSAGES)")
        n = re.search(rb"MESSAGES (\d+)", d[0]).group(1).decode() if typ == "OK" and d and d[0] else "?"
        print(f"  '{lab}' now holds {n} messages (direct)")


if __name__ == "__main__":
    main()
