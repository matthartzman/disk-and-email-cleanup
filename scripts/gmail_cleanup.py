#!/usr/bin/env python3
"""
gmail_cleanup.py - move old, low-value Gmail messages to TRASH by rule. Dry run by default.

SAFETY
  * Default run only reads Gmail and writes cleanup_plan.csv (every message it would trash). Nothing changes.
  * With --apply it still stops and asks you to type  TRASH <count>  before changing anything.
  * It only adds Gmail's Trash label. Trash keeps messages for 30 days, so everything is recoverable until you
    empty Trash or the 30 days pass. It never empties Trash and never expunges.
  * Messages are protected and never selected if they carry ANY of these labels: Starred, Sent, Draft, the
    taxonomy labels 0-Clients, 1-Channels, 2-Volunteer, 3-Thought Leadership, 4-Hartzman Partners LLC, 5-Personal,
    7-Retirement Planning, 8-Inbox, anything under 9-Archive & System/5-Legacy Archives, the label
    9-Archive & System/3-Newsletters & Notifications/Receipts & Statements, or 6-Job Search other than
    6-Job Search/Job Feeds (so 6-Job Search/General, /Prior Jobs/CAP and /Archive are protected).
    Mail whose subject looks like a receipt, statement, policy, payroll or tax document is also held back (--hold-subject).
    (Edit PROTECTED below to change this.)
  * Senders in --keep-senders-file are never selected.

RULES FILE (--rules), one per line, '#' starts a comment:
  label:<Gmail label name>:<days>     messages under that label (and its sublabels) older than <days> days
  from:<address or domain>:<days>     messages from that address or domain (anywhere in All Mail) older than <days>
Example:
  label:9-Archive & System/3-Newsletters & Notifications/Promos:90
  from:jobalerts-noreply@linkedin.com:60

Run
  python gmail_cleanup.py --gmail-user you@gmail.com --rules gmail_cleanup_rules.txt --out {GMAIL_CLEANUP}
  (review cleanup_plan.csv and the summary, then add --apply to trash)
"""
import argparse
import csv
import datetime as dt
import email
import email.header
import email.utils
import imaplib
import os
import re
import sys
import time
from collections import Counter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import export_gmail_old_mail as ex   # connect, live, parse_labels, when_of, before_str
from restore_gmail_export import utf7_encode


def q(name):
    """Quote a Gmail label/folder name for IMAP: '&' and non-ASCII must be modified-UTF-7 encoded ('&' -> '&-')."""
    return '"' + utf7_encode(name).replace("\\", "\\\\").replace('"', '\\"') + '"'

imaplib._MAXLINE = 100_000_000
BATCH = 500
PROTECTED = ["\\Starred", "\\Sent", "\\Draft", "0-Clients", "1-Channels", "2-Volunteer", "3-Thought Leadership",
             "4-Hartzman Partners LLC", "5-Personal", "7-Retirement Planning", "8-Inbox",
             "9-Archive & System/5-Legacy Archives",
             "9-Archive & System/3-Newsletters & Notifications/Receipts & Statements"]
SEARCHABLE_JOB = "6-Job Search/Job Feeds"


def uidvalidity(gm):
    d = gm.response("UIDVALIDITY")[1]
    return d[0].decode() if d and d[0] else ""


def is_protected(labels):
    for lab in labels:
        for p in PROTECTED:
            if lab == p or lab.startswith(p + "/"):
                return True
        if lab == "6-Job Search" or (lab.startswith("6-Job Search/") and lab != SEARCHABLE_JOB
                                     and not lab.startswith(SEARCHABLE_JOB + "/")):
            return True
    return False


def hdr(v):
    try:
        return str(email.header.make_header(email.header.decode_header(v or ""))).replace("\r", " ").replace("\n", " ")
    except Exception:
        return str(v or "")[:200]


def load_rules(path):
    rules = []
    with open(path, encoding="utf-8") as f:
        for n, line in enumerate(f, 1):
            line = line.split("#", 1)[0].strip()
            if not line:
                continue
            m = re.fullmatch(r"(label|from):(.+):(\d+)", line, re.I)
            if not m:
                sys.exit(f"{path} line {n}: expected  label:<name>:<days>  or  from:<sender>:<days>")
            rules.append((m.group(1).lower(), m.group(2).strip(), int(m.group(3))))
    return rules


def load_keep(path):
    out = []
    if path:
        with open(path, encoding="utf-8") as f:
            for line in f:
                line = line.split("#", 1)[0].strip().lower()
                if line:
                    out.append(line)
    return out


def kept(addr, keep):
    dom = addr.split("@")[-1]
    return any((k == addr) if "@" in k else (dom == k or dom.endswith("." + k)) for k in keep)


def fetch_details(gm, folder, uids):
    """Yield dict(uid, msgid, size, when, labels, addr, subject) for the UIDs in the selected folder."""
    items = "(UID X-GM-MSGID RFC822.SIZE INTERNALDATE X-GM-LABELS BODY.PEEK[HEADER.FIELDS (FROM SUBJECT)])"
    for i in range(0, len(uids), BATCH):
        chunk = b",".join(uids[i:i + BATCH]).decode()
        data = None
        for attempt in range(4):
            try:
                gm = ex.live(gm, force=(attempt > 0))
                if attempt > 0:
                    gm.select(q(folder), readonly=True)
                typ, data = gm.uid("FETCH", chunk, items)
                if typ == "OK":
                    break
            except (imaplib.IMAP4.abort, OSError):
                time.sleep(3)
        else:
            sys.exit("Repeated connection errors; nothing was changed. Run again.")
        j = 0
        while j < len(data):
            part = data[j]
            if isinstance(part, tuple):
                meta, h = part
                tail = data[j + 1] if j + 1 < len(data) and isinstance(data[j + 1], bytes) else b""
                blob = meta + b" " + tail
                j += 2 if tail else 1
            else:
                j += 1
                continue
            u = re.search(rb"UID (\d+)", blob); g = re.search(rb"X-GM-MSGID (\d+)", blob)
            if not (u and g):
                continue
            s = re.search(rb"RFC822\.SIZE (\d+)", blob)
            msg = email.message_from_bytes(h)
            yield {"uid": u.group(1).decode(), "msgid": g.group(1).decode(), "size": int(s.group(1)) if s else 0,
                   "when": ex.when_of(blob), "labels": ex.parse_labels(blob),
                   "addr": (email.utils.parseaddr(hdr(msg.get("From")))[1] or "").lower(),
                   "subject": hdr(msg.get("Subject"))}


def collect(gm, rules, keep):
    plan = {}            # msgid -> record
    stats = Counter(); skipped = Counter()
    for kind, target, days in rules:
        cutoff = dt.datetime.now() - dt.timedelta(days=days)
        folder = target if kind == "label" else ex.ALL_MAIL
        typ, _ = gm.select(q(folder), readonly=True)
        if typ != "OK":
            print(f"  cannot open {folder}; rule skipped")
            continue
        uv = uidvalidity(gm)
        crit = ["BEFORE", ex.before_str(cutoff)]
        if kind == "from":
            crit = ["FROM", f'"{target}"'] + crit
        typ, d = gm.uid("SEARCH", None, *crit)
        uids = d[0].split() if typ == "OK" and d and d[0] else []
        n_match = 0
        for m in fetch_details(gm, folder, uids):
            if kind == "from":
                a = m["addr"]
                ok = (a == target.lower()) if "@" in target else (a.split("@")[-1] == target.lower() or a.split("@")[-1].endswith("." + target.lower()))
                if not ok:
                    continue
            if is_protected(m["labels"]):
                skipped["protected label"] += 1; continue
            if kept(m["addr"], keep):
                skipped["keep list"] += 1; continue
            n_match += 1
            rec = plan.setdefault(m["msgid"], dict(m, folder=folder, uidvalidity=uv, rule=f"{kind}:{target}:{days}"))
        stats[f"{kind}:{target} (older than {days}d)"] = n_match
        print(f"  {kind}:{target}:{days}  ->  {n_match} eligible", flush=True)
    return plan, stats, skipped


def main():
    ap = argparse.ArgumentParser(description="Move old low-value Gmail messages to Trash by rule (see file header).")
    ap.add_argument("--gmail-user", required=True)
    ap.add_argument("--rules", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--keep-senders-file")
    ap.add_argument("--min-sender-messages", type=int, default=5,
                    help="hold back senders with fewer than this many messages in the plan (low-volume senders are "
                         "more likely to be real people). Default 5; 0 turns it off.")
    ap.add_argument("--hold-subject", default=r"receipt|invoice|statement|confirmation|itinerary|your order|booking|tax|password|verification|"
                                              r"payroll|1099|w-?2|policy|claim|renewal|payment|deposit|insurance|warranty|agreement|contract|signature|engagement",
                    help="hold back messages whose subject matches this regex (case-insensitive); '' turns it off")
    ap.add_argument("--apply", action="store_true", help="after the summary, ask to move the messages to Trash")
    ap.add_argument("--visible", action="store_true")
    args = ap.parse_args()
    rules = load_rules(args.rules)
    keep = load_keep(args.keep_senders_file)
    os.makedirs(args.out, exist_ok=True)
    gm = ex.connect(args.gmail_user, args.visible)
    print(f"\n{len(rules)} rules. Searching (read-only) ...", flush=True)
    plan, stats, skipped = collect(gm, rules, keep)

    held = []
    cnt = Counter(r["addr"] for r in plan.values())
    subj_re = re.compile(args.hold_subject, re.I) if args.hold_subject else None
    for k in list(plan):
        r = plan[k]
        why = None
        if args.min_sender_messages and cnt[r["addr"]] < args.min_sender_messages:
            why = f"sender has under {args.min_sender_messages} messages in plan"
        elif subj_re and subj_re.search(r["subject"] or ""):
            why = "subject looks like a receipt/confirmation"
        if why:
            held.append(dict(plan.pop(k), why=why))
    if held:
        hp = os.path.join(args.out, "cleanup_held_back.csv")
        with open(hp, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["why", "date", "sender", "subject", "labels", "rule"])
            for r in sorted(held, key=lambda r: (r["why"], r["addr"])):
                w.writerow([r["why"], r["when"].strftime("%Y-%m-%d") if r["when"] else "", r["addr"],
                            r["subject"][:150], "|".join(r["labels"]), r["rule"]])
        print(f"\nHeld back {len(held)} messages for safety (not in the plan): {hp}")
    rows = sorted(plan.values(), key=lambda r: (r["rule"], r["addr"]))
    path = os.path.join(args.out, "cleanup_plan.csv")
    try:
        open(path, "a").close()
    except PermissionError:      # e.g. the file is open in Excel
        path = os.path.join(args.out, "cleanup_plan_" + dt.datetime.now().strftime("%H%M%S") + ".csv")
        print(f"\n(cleanup_plan.csv is open in another program; writing {path} instead)")
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["rule", "date", "mb", "sender", "subject", "labels", "folder", "uid", "gm_msgid"])
        for r in rows:
            w.writerow([r["rule"], r["when"].strftime("%Y-%m-%d") if r["when"] else "", round(r["size"] / 1048576, 2),
                        r["addr"], r["subject"][:150], "|".join(r["labels"]), r["folder"], r["uid"], r["msgid"]])
    tot = sum(r["size"] for r in rows)
    print(f"\n{len(rows)} unique messages would go to Trash ({round(tot / 1048576)} MB).")
    for k, v in skipped.items():
        print(f"  left alone ({k}): {v}")
    print("Top senders in this plan:")
    for a, n in Counter(r["addr"] for r in rows).most_common(15):
        print(f"  {n:6}  {a}")
    print(f"\nPlan written to {path}. Nothing has been changed.")
    if not args.apply or not rows:
        if not args.apply:
            print("Review the plan, then add --apply to move these to Trash (30-day recovery).")
        return

    phrase = f"TRASH {len(rows)}"
    ans = input(f"\nType exactly '{phrase}' to move these {len(rows)} messages to Gmail Trash, anything else cancels: ")
    if ans.strip() != phrase:
        print("Cancelled. Nothing was changed.")
        return
    done = 0
    by_folder = {}
    for r in rows:
        by_folder.setdefault((r["folder"], r["uidvalidity"]), []).append(r)
    log = open(os.path.join(args.out, "trashed_log.csv"), "a", newline="", encoding="utf-8")
    lw = csv.writer(log)
    for (folder, uv), items in by_folder.items():
        gm = ex.live(gm)
        typ, _ = gm.select(q(folder))                 # read-write
        if typ != "OK" or uidvalidity(gm) != uv:
            print(f"  skipped {folder}: could not reopen it unchanged"); continue
        for i in range(0, len(items), 200):
            chunk = items[i:i + 200]
            typ, _ = gm.uid("STORE", ",".join(r["uid"] for r in chunk), "+X-GM-LABELS", "(\\Trash)")
            if typ == "OK":
                for r in chunk:
                    lw.writerow([dt.datetime.now().isoformat(timespec="seconds"), r["msgid"], r["addr"], r["subject"][:100]])
                done += len(chunk)
        log.flush()
        print(f"  {folder}: {len(items)} processed")
    log.close()
    print(f"\nMoved {done} messages to Trash. They stay recoverable in Gmail's Trash for 30 days. "
          "Nothing was permanently deleted. Log: trashed_log.csv")


if __name__ == "__main__":
    main()
