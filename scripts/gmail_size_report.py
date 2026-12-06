#!/usr/bin/env python3
"""
gmail_size_report.py - READ-ONLY report of where the space is in a Gmail mailbox.

Nothing is changed, moved, labelled or deleted. It only reads message sizes, dates, labels and the From and
Subject headers (not bodies or attachments), then writes summaries so you can see what is using the space.

Writes to --out:
  size_by_year.csv       messages and MB per year received
  size_by_label.csv      per label (a message with several labels counts under each)
  size_by_sender.csv     top 500 sender addresses by total MB
  size_by_domain.csv     top 300 sender domains by total MB
  size_buckets.csv       how many messages and MB fall in each size band (under 100 KB ... over 25 MB)
  largest_messages.csv   the largest 500 messages: date, size, sender, subject, labels
and prints the headline numbers. Sizes are the message sizes Gmail reports (RFC822.SIZE); they are close to
what counts against your quota but not exact. Drive and Photos also count against the same Google storage:
check one.google.com/storage for that split.

Spam and Trash are not in All Mail but do count against storage; their totals are reported separately.

Run (Gmail app password needed; GMAIL_PW is used if set):
  python gmail_size_report.py --gmail-user you@gmail.com --out {GMAIL_SIZE_REPORT}
Options: --no-senders (faster: skip the From/Subject headers; sender and largest-message reports are then omitted)
         --since 2024-01-01 (only messages received on or after this date)
Runtime: about 10 to 25 minutes for ~180,000 messages. The connection is re-made automatically if it drops.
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
from collections import defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import export_gmail_old_mail as ex   # reuse: connect, live, parse_labels, when_of, q

imaplib._MAXLINE = 100_000_000
BATCH = 500
BANDS = [(0, 100 * 1024, "under 100 KB"), (100 * 1024, 1024 ** 2, "100 KB - 1 MB"),
         (1024 ** 2, 5 * 1024 ** 2, "1 - 5 MB"), (5 * 1024 ** 2, 10 * 1024 ** 2, "5 - 10 MB"),
         (10 * 1024 ** 2, 25 * 1024 ** 2, "10 - 25 MB"), (25 * 1024 ** 2, 10 ** 12, "over 25 MB")]


def mb(b):
    return round(b / 1048576, 1)


def decode_hdr(v):
    if not v:
        return ""
    try:
        return str(email.header.make_header(email.header.decode_header(v))).replace("\r", " ").replace("\n", " ")
    except Exception:
        return str(v)[:200]


def scan(imap, folder, headers, since):
    """Yield dicts (size, when, labels, addr, subject) for every message in the folder."""
    typ, _ = imap.select(ex.q(folder), readonly=True)
    if typ != "OK":
        print(f"  cannot open {folder}; skipped")
        return
    crit = ["ALL"] if not since else ["SINCE", ex.before_str(since)]
    typ, data = imap.uid("SEARCH", None, *crit)
    uids = data[0].split() if typ == "OK" and data and data[0] else []
    print(f"{folder}: {len(uids)} messages. Reading ...", flush=True)
    items = "(UID RFC822.SIZE INTERNALDATE X-GM-LABELS" + (" BODY.PEEK[HEADER.FIELDS (FROM SUBJECT)])" if headers else ")")
    done = 0
    for i in range(0, len(uids), BATCH):
        chunk = b",".join(uids[i:i + BATCH]).decode()
        data = None
        for attempt in range(4):
            try:
                imap = ex.live(imap, force=(attempt > 0))
                if attempt > 0:
                    imap.select(ex.q(folder), readonly=True)
                typ, data = imap.uid("FETCH", chunk, items)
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
                meta, hdr = part
                tail = data[j + 1] if j + 1 < len(data) and isinstance(data[j + 1], bytes) else b""
                blob = meta + b" " + tail
                j += 2 if tail else 1
            else:
                blob, hdr = part if isinstance(part, bytes) else b"", b""
                j += 1
            if not isinstance(blob, bytes) or not re.search(rb"UID \d+", blob):
                continue
            s = re.search(rb"RFC822\.SIZE (\d+)", blob)
            addr = subj = ""
            if headers and hdr:
                msg = email.message_from_bytes(hdr)
                addr = (email.utils.parseaddr(decode_hdr(msg.get("From")))[1] or "").lower()
                subj = decode_hdr(msg.get("Subject"))
            yield {"size": int(s.group(1)) if s else 0, "when": ex.when_of(blob),
                   "labels": ex.parse_labels(blob) if folder == ex.ALL_MAIL else [], "addr": addr, "subject": subj}
            done += 1
        if (i // BATCH) % 10 == 9:
            print(f"  {done}/{len(uids)}", flush=True)


def write(path, header, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)


def main():
    ap = argparse.ArgumentParser(description="Read-only Gmail size report.")
    ap.add_argument("--gmail-user", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--no-senders", action="store_true")
    ap.add_argument("--since", help="only messages received on/after YYYY-MM-DD")
    ap.add_argument("--visible", action="store_true")
    args = ap.parse_args()
    since = dt.datetime.strptime(args.since, "%Y-%m-%d") if args.since else None
    headers = not args.no_senders
    os.makedirs(args.out, exist_ok=True)

    gm = ex.connect(args.gmail_user, args.visible)
    by_year = defaultdict(lambda: [0, 0])
    by_label = defaultdict(lambda: [0, 0])
    by_sender = defaultdict(lambda: [0, 0])
    by_domain = defaultdict(lambda: [0, 0])
    bands = [[0, 0] for _ in BANDS]
    big = []
    tot_n = tot_b = 0
    for m in scan(gm, ex.ALL_MAIL, headers, since):
        tot_n += 1; tot_b += m["size"]
        y = m["when"].year if m["when"] else 0
        by_year[y][0] += 1; by_year[y][1] += m["size"]
        for lab in m["labels"]:
            by_label[lab][0] += 1; by_label[lab][1] += m["size"]
        if headers and m["addr"]:
            by_sender[m["addr"]][0] += 1; by_sender[m["addr"]][1] += m["size"]
            d = m["addr"].split("@")[-1]
            by_domain[d][0] += 1; by_domain[d][1] += m["size"]
        for k, (lo, hi, _n) in enumerate(BANDS):
            if lo <= m["size"] < hi:
                bands[k][0] += 1; bands[k][1] += m["size"]
                break
        if headers and m["size"] >= 1024 ** 2:
            big.append(m)
            if len(big) > 5000:
                big.sort(key=lambda x: -x["size"]); del big[1000:]
    extra = {}
    if not since:
        for folder in ("[Gmail]/Spam", "[Gmail]/Trash"):
            gm = ex.live(gm)
            n = b = 0
            for m in scan(gm, folder, False, None):
                n += 1; b += m["size"]
            extra[folder] = (n, b)

    P = lambda n: os.path.join(args.out, n)
    srt = lambda d: sorted(d.items(), key=lambda kv: -kv[1][1])
    write(P("size_by_year.csv"), ["year", "messages", "mb"], [[y, v[0], mb(v[1])] for y, v in sorted(by_year.items())])
    write(P("size_by_label.csv"), ["label", "messages", "mb"], [[k, v[0], mb(v[1])] for k, v in srt(by_label)])
    write(P("size_buckets.csv"), ["band", "messages", "mb"], [[BANDS[k][2], bands[k][0], mb(bands[k][1])] for k in range(len(BANDS))])
    if headers:
        write(P("size_by_sender.csv"), ["sender", "messages", "mb"], [[k, v[0], mb(v[1])] for k, v in srt(by_sender)[:500]])
        write(P("size_by_domain.csv"), ["domain", "messages", "mb"], [[k, v[0], mb(v[1])] for k, v in srt(by_domain)[:300]])
        big.sort(key=lambda x: -x["size"])
        write(P("largest_messages.csv"), ["date", "mb", "sender", "subject", "labels"],
              [[m["when"].strftime("%Y-%m-%d") if m["when"] else "", mb(m["size"]), m["addr"], m["subject"][:150],
                "|".join(m["labels"])] for m in big[:500]])

    print(f"\nAll Mail{' since ' + args.since if since else ''}: {tot_n} messages, {mb(tot_b)} MB ({round(tot_b / 1073741824, 1)} GB)")
    for f, (n, b) in extra.items():
        print(f"{f}: {n} messages, {mb(b)} MB")
    print("\nBy year:")
    for y, v in sorted(by_year.items()):
        print(f"  {y}: {v[0]:7} messages  {mb(v[1]):9} MB")
    print("\nBy size band:")
    for k in range(len(BANDS)):
        print(f"  {BANDS[k][2]:14} {bands[k][0]:7} messages  {mb(bands[k][1]):9} MB")
    if headers:
        print("\nTop 15 senders by total size:")
        for k, v in srt(by_sender)[:15]:
            print(f"  {mb(v[1]):9} MB  {v[0]:6} msgs  {k}")
        print("\nTop 10 largest messages:")
        for m in big[:10]:
            print(f"  {mb(m['size']):7} MB  {m['when'].strftime('%Y-%m-%d') if m['when'] else '':10}  {m['addr']}  {m['subject'][:60]}")
    print(f"\nCSV reports in {args.out}. Nothing was changed in Gmail.")


if __name__ == "__main__":
    main()
