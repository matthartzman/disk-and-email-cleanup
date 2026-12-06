#!/usr/bin/env python3
"""
comcast_check.py - READ-ONLY health check of the Comcast mailbox after the Inbox sweep. Changes nothing.

Prints: every folder with its message count; the Inbox split (total, flagged, older than N days and unflagged = what the
sweep should have moved, newer than N days); the oldest message still in the Inbox; and the size of "Inbox Archive".

  python comcast_check.py --comcast-user <comcast address>
Options: --days 7   --visible   (password prompted, hidden, or COMCAST_PW)
"""
import argparse
import datetime as dt
import imaplib
import re
import sys

import archive_comcast_to_gmail as ac

imaplib._MAXLINE = 100_000_000


def count(cc, folder, *criteria):
    typ, _ = cc.select(ac.q(folder), readonly=True)
    if typ != "OK":
        return None
    typ, data = cc.uid("SEARCH", None, *(criteria or ("ALL",)))
    return len(data[0].split()) if typ == "OK" and data and data[0] else 0


def list_folders(cc):
    typ, data = cc.list()
    out = []
    for line in data or []:
        if isinstance(line, bytes):
            m = re.match(rb'\((.*?)\) "(.*?)" (.*)$', line)
            if m and b"\\Noselect" not in m.group(1):
                raw = m.group(3).decode("utf-8", "replace").strip().strip('"')
                out.append(ac.dec(raw))
    return sorted(out)


def main():
    ap = argparse.ArgumentParser(description="Read-only Comcast health check.")
    ap.add_argument("--comcast-user", required=True)
    ap.add_argument("--days", type=int, default=7)
    ap.add_argument("--visible", action="store_true")
    a = ap.parse_args()
    cc = ac.connect(ac.COMCAST_HOST, a.comcast_user, "Comcast", a.visible)
    cutoff = dt.datetime.now() - dt.timedelta(days=a.days)
    before = f"{cutoff.day}-{ac.MONTHS[cutoff.month - 1]}-{cutoff.year}"

    print("\nFOLDERS (message counts)")
    folders = list_folders(cc)
    for f in folders:
        n = count(cc, f)
        print(f"  {'?' if n is None else n:>7}  {f}")

    print(f"\nINBOX (sweep keeps flagged mail and the last {a.days} days; everything else should have moved)")
    total = count(cc, "INBOX")
    flagged = count(cc, "INBOX", "FLAGGED")
    old_unflagged = count(cc, "INBOX", "BEFORE", before, "UNFLAGGED")
    recent = count(cc, "INBOX", "SINCE", before)
    print(f"  total in INBOX ................................. {total}")
    print(f"  flagged (kept) ................................. {flagged}")
    print(f"  newer than {a.days} days (kept) .......................... {recent}")
    print(f"  older than {a.days} days and NOT flagged (should be 0) .... {old_unflagged}")
    verdict = "The sweep took effect." if old_unflagged == 0 else (
        "The sweep did NOT fully take effect: these older unflagged messages are still in the Inbox.")
    print(f"  -> {verdict}")

    cc.select(ac.q("INBOX"), readonly=True)
    typ, data = cc.uid("SEARCH", None, "ALL")
    uids = data[0].split() if typ == "OK" and data and data[0] else []
    if uids:
        typ, res = cc.uid("FETCH", uids[0], "(INTERNALDATE)")
        txt = b" ".join(p if isinstance(p, bytes) else b"" for p in (res or []))
        m = re.search(rb'INTERNALDATE "([^"]+)"', txt)
        print(f"  oldest message by UID in INBOX: {m.group(1).decode() if m else 'unknown'}")

    print('\n"Inbox Archive" (where the sweep moved mail):', count(cc, "Inbox Archive"))
    print("\nNothing was changed.")


if __name__ == "__main__":
    main()
