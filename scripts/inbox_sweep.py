#!/usr/bin/env python3
"""
inbox_sweep.py - move everything older than N days (default 7) OUT of an Inbox, except flagged/starred mail.

Nothing is deleted.
  --account gmail    : removes the Inbox label from old, unstarred messages (they stay in All Mail and keep
                       every other label). Fully reversible by re-adding the Inbox label.
  --account comcast  : moves old, unflagged Inbox messages into the Comcast folder "Inbox Archive"
                       (created if missing). Run the Comcast --remove-junk step FIRST, because junk removal
                       only looks in INBOX.
Dry run by default (counts only). Add --apply, then type the phrase it shows.

  python inbox_sweep.py --account gmail   --user <gmail address>
  python inbox_sweep.py --account comcast --user <comcast address>
Options: --days 7   --apply   --visible   Passwords: prompted (hidden) or GMAIL_PW / COMCAST_PW.
"""
import argparse
import datetime as dt
import imaplib
import sys

import archive_comcast_to_gmail as ac

imaplib._MAXLINE = 100_000_000
MONTHS = ac.MONTHS
DEST = "Inbox Archive"


def before(d):
    return f"{d.day}-{MONTHS[d.month - 1]}-{d.year}"


def find_uids(imap, cutoff):
    typ, _ = imap.select("INBOX", readonly=True)
    if typ != "OK":
        sys.exit("Cannot open INBOX.")
    typ, data = imap.uid("SEARCH", None, "BEFORE", before(cutoff), "UNFLAGGED")
    if typ != "OK":
        sys.exit("Search failed; nothing was changed.")
    uids = data[0].split() if data and data[0] else []
    typ, data = imap.uid("SEARCH", None, "ALL")
    total = len(data[0].split()) if typ == "OK" and data and data[0] else 0
    typ, data = imap.uid("SEARCH", None, "FLAGGED")
    flagged = len(data[0].split()) if typ == "OK" and data and data[0] else 0
    return uids, total, flagged


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--account", required=True, choices=["gmail", "comcast"])
    ap.add_argument("--user", required=True)
    ap.add_argument("--days", type=int, default=7)
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--visible", action="store_true")
    a = ap.parse_args()

    host = ac.GMAIL_HOST if a.account == "gmail" else ac.COMCAST_HOST
    imap = ac.connect(host, a.user, a.account.capitalize(), a.visible)
    cutoff = dt.datetime.now() - dt.timedelta(days=a.days)
    uids, total, flagged = find_uids(imap, cutoff)
    print(f"\nInbox: {total} messages, {flagged} flagged/starred (always kept).")
    print(f"{len(uids)} messages older than {a.days} days (before {cutoff:%Y-%m-%d}) and not flagged will be moved out of the Inbox.")
    print(f"{total - len(uids)} will stay in the Inbox.")
    if not a.apply:
        print("\nDRY RUN. Nothing was changed. Add --apply to do it.")
        return
    if not uids:
        return
    phrase = f"SWEEP {len(uids)}"
    if input(f"\nType exactly '{phrase}' to continue, anything else cancels: ").strip() != phrase:
        print("Cancelled. Nothing was changed.")
        return

    typ, _ = imap.select("INBOX")   # read-write
    if typ != "OK":
        sys.exit("Cannot open INBOX read-write.")
    if a.account == "comcast":
        imap.create(ac.q(DEST))     # fine if it already exists
        typ, _ = imap.select("INBOX")
    done = 0
    for i in range(0, len(uids), 200):
        chunk = b",".join(uids[i:i + 200]).decode()
        imap = ac.live(imap)
        if a.account == "gmail":
            typ, _ = imap.uid("STORE", chunk, "-X-GM-LABELS", "(\\Inbox)")
            if typ != "OK":
                sys.exit(f"STORE failed after {done} messages; the rest were not changed.")
        else:
            typ, _ = imap.uid("COPY", chunk, ac.q(DEST))
            if typ != "OK":
                sys.exit(f"COPY failed after {done} messages; nothing further was changed.")
            imap.uid("STORE", chunk, "+FLAGS.SILENT", "(\\Deleted)")
            imap.expunge()
        done += len(chunk.split(","))
        if (i // 200) % 10 == 9:
            print(f"  {done}/{len(uids)}", flush=True)
    where = "out of the Gmail Inbox (still in All Mail)" if a.account == "gmail" else f"to the '{DEST}' folder"
    print(f"\nMoved {done} messages {where}. Nothing was deleted.")


if __name__ == "__main__":
    main()
