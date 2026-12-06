#!/usr/bin/env python3
"""
triage_comcast_inbox.py  --  READ-ONLY sender analysis of a Comcast folder (default INBOX).

Nothing is copied, moved, flagged or deleted. The folder is opened with EXAMINE
(read-only) and only headers are fetched (BODY.PEEK), so messages are not even
marked as read.

For every message older than --min-age days it records: sender address, size,
date, and whether it looks like bulk mail (has a List-Unsubscribe header, or
Precedence: bulk/list/junk).

Outputs (in --out):
  sender_summary.csv   one row per sender: messages, bulk messages, MB, first/last date
  domain_summary.csv   same, grouped by sender domain
  likely_personal.csv  senders with NO bulk-flagged messages (real people, banks, receipts)
  summary.txt          totals: bulk vs non-bulk, count and MB

Passwords: prompted (hidden), or --visible, or the COMCAST_PW environment variable.
Never written to disk or logged.

Usage
  python triage_comcast_inbox.py --user <comcast address> --out {WORK}\\triage_inbox
"""
import argparse
import csv
import datetime as dt
import email
import email.header
import email.utils
import getpass
import imaplib
import os
import re
import sys
import time
from collections import defaultdict

imaplib._MAXLINE = 100_000_000

HOST = "imap.comcast.net"
BATCH = 400


def q(name):
    return '"' + name.replace("&", "&-").replace("\\", "\\\\").replace('"', '\\"') + '"'


def connect(user, visible):
    pw = os.environ.get("COMCAST_PW")
    if pw:
        print("Using COMCAST_PW from the environment.")
    elif visible:
        pw = input(f"Comcast password for {user} (VISIBLE as you type): ")
    else:
        pw = getpass.getpass(f"Comcast password for {user} (hidden; type it and press Enter): ")
    print(f"Connecting to {HOST} ...", flush=True)
    imap = imaplib.IMAP4_SSL(HOST, 993, timeout=120)
    try:
        imap.login(user, pw.strip())
    except imaplib.IMAP4.error as e:
        sys.exit(f"Login failed: {e}")
    print("Login OK.", flush=True)
    return imap


def hdr_text(v):
    if not v:
        return ""
    try:
        return str(email.header.make_header(email.header.decode_header(v)))
    except Exception:
        return str(v)


def fetch_rows(imap, uids, cutoff):
    items = "(UID RFC822.SIZE INTERNALDATE BODY.PEEK[HEADER.FIELDS (FROM LIST-UNSUBSCRIBE PRECEDENCE)])"
    for i in range(0, len(uids), BATCH):
        chunk = uids[i:i + BATCH]
        data = None
        for attempt in range(3):
            try:
                typ, data = imap.uid("FETCH", b",".join(chunk).decode(), items)
                break
            except (imaplib.IMAP4.abort, OSError):
                if attempt == 2:
                    raise
                time.sleep(3)
        if typ != "OK":
            continue
        for part in data:
            if not isinstance(part, tuple):
                continue
            meta, body = part
            size = re.search(rb"RFC822\.SIZE (\d+)", meta)
            size = int(size.group(1)) if size else 0
            tt = imaplib.Internaldate2tuple(meta)
            when = dt.datetime(*tt[:6]) if tt else None
            if when and when >= cutoff:
                continue
            msg = email.message_from_bytes(body)
            name, addr = email.utils.parseaddr(hdr_text(msg.get("From", "")))
            addr = (addr or "(unknown)").lower()
            domain = addr.split("@")[-1] if "@" in addr else addr
            prec = (msg.get("Precedence") or "").strip().lower()
            bulk = bool(msg.get("List-Unsubscribe")) or prec in ("bulk", "list", "junk")
            yield addr, domain, name, size, when, bulk


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--user", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--folder", default="INBOX")
    ap.add_argument("--min-age", type=int, default=90, help="only messages older than N days (default 90)")
    ap.add_argument("--visible", action="store_true")
    args = ap.parse_args()
    os.makedirs(args.out, exist_ok=True)
    cutoff = dt.datetime.now() - dt.timedelta(days=args.min_age)

    imap = connect(args.user, args.visible)
    typ, _ = imap.select(q(args.folder), readonly=True)
    if typ != "OK":
        sys.exit(f"Cannot open folder {args.folder!r}.")
    typ, data = imap.uid("SEARCH", None, "ALL")
    uids = data[0].split() if typ == "OK" and data and data[0] else []
    print(f"{args.folder}: {len(uids)} messages; analysing those before {cutoff:%d-%b-%Y} ...", flush=True)

    by_sender = defaultdict(lambda: {"n": 0, "bulk": 0, "bytes": 0, "first": None, "last": None, "name": ""})
    by_domain = defaultdict(lambda: {"n": 0, "bulk": 0, "bytes": 0, "senders": set()})
    tot = {"n": 0, "bytes": 0, "bulk_n": 0, "bulk_bytes": 0}
    done = 0
    for addr, domain, name, size, when, bulk in fetch_rows(imap, uids, cutoff):
        s = by_sender[addr]
        s["n"] += 1
        s["bytes"] += size
        s["bulk"] += 1 if bulk else 0
        if name and not s["name"]:
            s["name"] = name
        if when:
            s["first"] = when if not s["first"] or when < s["first"] else s["first"]
            s["last"] = when if not s["last"] or when > s["last"] else s["last"]
        d = by_domain[domain]
        d["n"] += 1
        d["bytes"] += size
        d["bulk"] += 1 if bulk else 0
        d["senders"].add(addr)
        tot["n"] += 1
        tot["bytes"] += size
        if bulk:
            tot["bulk_n"] += 1
            tot["bulk_bytes"] += size
        done += 1
        if done % 5000 == 0:
            print(f"  {done} analysed", flush=True)
    imap.logout()

    mb = lambda b: round(b / 1048576, 1)
    fmt = lambda d: d.strftime("%Y-%m-%d") if d else ""

    rows = sorted(by_sender.items(), key=lambda kv: -kv[1]["n"])
    with open(os.path.join(args.out, "sender_summary.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["sender", "display_name", "messages", "bulk_messages", "mb", "first", "last"])
        for a, s in rows:
            w.writerow([a, s["name"], s["n"], s["bulk"], mb(s["bytes"]), fmt(s["first"]), fmt(s["last"])])
    with open(os.path.join(args.out, "likely_personal.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["sender", "display_name", "messages", "mb", "first", "last"])
        for a, s in rows:
            if s["bulk"] == 0:
                w.writerow([a, s["name"], s["n"], mb(s["bytes"]), fmt(s["first"]), fmt(s["last"])])
    drows = sorted(by_domain.items(), key=lambda kv: -kv[1]["n"])
    with open(os.path.join(args.out, "domain_summary.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["domain", "messages", "bulk_messages", "mb", "distinct_senders"])
        for dname, d in drows:
            w.writerow([dname, d["n"], d["bulk"], mb(d["bytes"]), len(d["senders"])])

    personal = [(a, s) for a, s in rows if s["bulk"] == 0]
    p_n = sum(s["n"] for _, s in personal)
    p_b = sum(s["bytes"] for _, s in personal)
    summary = (
        f"Folder analysed                 : {args.folder} (older than {args.min_age} days)\n"
        f"Messages                        : {tot['n']}  ({mb(tot['bytes'])} MB)\n"
        f"  flagged bulk (unsubscribe)    : {tot['bulk_n']}  ({mb(tot['bulk_bytes'])} MB)\n"
        f"  not flagged bulk              : {tot['n'] - tot['bulk_n']}  ({mb(tot['bytes'] - tot['bulk_bytes'])} MB)\n"
        f"Distinct senders                : {len(by_sender)}\n"
        f"Senders with no bulk messages   : {len(personal)}  ({p_n} messages, {mb(p_b)} MB)\n"
    )
    with open(os.path.join(args.out, "summary.txt"), "w", encoding="utf-8") as f:
        f.write(summary)

    print("\n" + summary)
    print("Top 30 senders by message count:")
    for a, s in rows[:30]:
        print(f"  {s['n']:6}  bulk {s['bulk']:6}  {mb(s['bytes']):8} MB  {a}")
    print("\nTop 15 domains:")
    for dname, d in drows[:15]:
        print(f"  {d['n']:6}  bulk {d['bulk']:6}  {mb(d['bytes']):8} MB  {dname}  ({len(d['senders'])} senders)")
    print(f"\nFiles written to {args.out}. Nothing was changed on Comcast.")


if __name__ == "__main__":
    main()
