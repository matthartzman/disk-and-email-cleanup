#!/usr/bin/env python3
"""
verify_comcast_copy.py  --  READ-ONLY check of which Gmail messages in the label
"0 - Comcast email" also exist in the Comcast mailbox.

What it does
  1. Logs into Comcast IMAP and reads the Message-ID header of every message in
     every folder (EXAMINE / read-only; nothing is changed or deleted).
  2. Logs into Gmail IMAP and reads the Message-ID (plus Gmail's own ids) of every
     message in the label.
  3. Compares them and writes three files next to this script's output folder:
       verified_in_comcast.csv   Gmail messages whose Message-ID is in Comcast
       missing_from_comcast.csv  Gmail messages NOT found in Comcast (keep these!)
       no_message_id.csv         Gmail messages with no usable Message-ID (keep these!)
     plus summary.txt with the counts.

Passwords
  You are prompted for each one (hidden). They are never written to disk or logged.
  Gmail needs an App Password (Google Account > Security > 2-Step Verification >
  App passwords). Comcast/Xfinity needs a "Secure Mail Key" or app password for
  third-party mail apps (Xfinity account > Security).

Usage
  python verify_comcast_copy.py --comcast-user <comcast address> ^
      --gmail-user <gmail address> --out {WORK}\\comcast_verify
Add --limit 500 to test on a small slice first.
"""
import argparse
import csv
import getpass
import imaplib
import os
import re
import sys
import time

COMCAST_HOST = "imap.comcast.net"
GMAIL_HOST = "imap.gmail.com"
GMAIL_LABEL = "0 - Comcast email"
BATCH = 400

MSGID_RE = re.compile(rb"<([^<>\s]+)>")


def norm_msgid(raw: bytes):
    """Return a normalized Message-ID (lowercase, no brackets) or None."""
    if not raw:
        return None
    m = MSGID_RE.search(raw)
    if m:
        return m.group(1).decode("ascii", "replace").strip().lower()
    s = raw.decode("ascii", "replace").split(":", 1)[-1].strip().strip("<>").lower()
    return s or None


def quote(name: str) -> str:
    return '"' + name.replace("\\", "\\\\").replace('"', '\\"') + '"'


VISIBLE = False  # set by --visible


def connect(host, user, label):
    # Order: environment variable (COMCAST_PW / GMAIL_PW), then visible prompt, then hidden prompt.
    pw = os.environ.get(f"{label.upper()}_PW")
    if pw:
        print(f"Using {label.upper()}_PW from the environment.")
    elif VISIBLE:
        pw = input(f"{label} password for {user} (VISIBLE as you type): ")
    else:
        pw = getpass.getpass(f"{label} password for {user} (hidden; type it and press Enter): ")
    pw = pw.strip()
    print(f"Connecting to {host} ...", flush=True)
    imap = imaplib.IMAP4_SSL(host, 993, timeout=60)
    try:
        imap.login(user, pw)
    except imaplib.IMAP4.error as e:
        sys.exit(f"{label} login failed: {e}")
    print(f"{label} login OK.", flush=True)
    return imap


def parse_list_line(line: bytes):
    """Return (flags, delimiter, name) from an IMAP LIST response line."""
    m = re.match(rb'\((?P<flags>.*?)\) (?P<delim>"[^"]*"|NIL) (?P<name>.*)$', line)
    if not m:
        return None
    name = m.group("name").strip()
    if name.startswith(b'"') and name.endswith(b'"'):
        name = name[1:-1].replace(b'\\"', b'"').replace(b"\\\\", b"\\")
    return m.group("flags").decode(), m.group("delim"), name.decode("ascii", "replace")


def fetch_headers(imap, uids, want_gm=False):
    """Yield (uid, msgid_or_None, gm_msgid, gm_thrid) for the given UIDs."""
    items = "(UID BODY.PEEK[HEADER.FIELDS (MESSAGE-ID)]"
    if want_gm:
        items += " X-GM-MSGID X-GM-THRID"
    items += ")"
    for i in range(0, len(uids), BATCH):
        chunk = uids[i:i + BATCH]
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
            uid = re.search(rb"UID (\d+)", meta)
            gm = re.search(rb"X-GM-MSGID (\d+)", meta)
            th = re.search(rb"X-GM-THRID (\d+)", meta)
            yield (
                uid.group(1).decode() if uid else "",
                norm_msgid(body),
                gm.group(1).decode() if gm else "",
                th.group(1).decode() if th else "",
            )


def read_comcast_ids(imap, limit):
    ids = set()
    typ, folders = imap.list()
    if typ != "OK":
        sys.exit("Could not list Comcast folders.")
    names = []
    for line in folders:
        if not line:
            continue
        parsed = parse_list_line(line)
        if not parsed:
            continue
        flags, _delim, name = parsed
        if "\\Noselect" in flags or "\\NonExistent" in flags:
            continue
        names.append(name)
    print(f"Comcast folders to read: {len(names)}")
    for name in names:
        typ, _ = imap.select(quote(name), readonly=True)
        if typ != "OK":
            print(f"  skip (cannot open): {name}")
            continue
        typ, data = imap.uid("SEARCH", None, "ALL")
        uids = data[0].split() if typ == "OK" and data and data[0] else []
        if limit:
            uids = uids[:limit]
        count = 0
        for _uid, mid, _g, _t in fetch_headers(imap, uids):
            if mid:
                ids.add(mid)
            count += 1
            if count % 5000 == 0:
                print(f"  {name}: {count}/{len(uids)}")
        print(f"  {name}: {len(uids)} messages")
    return ids


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--comcast-user", required=True)
    ap.add_argument("--gmail-user", required=True)
    ap.add_argument("--out", required=True, help="output folder")
    ap.add_argument("--limit", type=int, default=0,
                    help="test mode: check only N Gmail messages, spread evenly across the whole label")
    ap.add_argument("--comcast-limit", type=int, default=0,
                    help="debug only: cap messages read per Comcast folder (makes matches unreliable)")
    ap.add_argument("--allow-capped", action="store_true",
                    help="proceed even if Gmail reports a round IMAP cap such as 10000")
    ap.add_argument("--visible", action="store_true",
                    help="show password as you type (use if the hidden prompt does not accept input)")
    args = ap.parse_args()
    global VISIBLE
    VISIBLE = args.visible
    os.makedirs(args.out, exist_ok=True)

    print("== Comcast (read-only) ==")
    cc = connect(COMCAST_HOST, args.comcast_user, "Comcast")
    comcast_ids = read_comcast_ids(cc, args.comcast_limit)
    cc.logout()
    print(f"Comcast distinct Message-IDs: {len(comcast_ids)}")

    print("== Gmail label (read-only) ==")
    gm = connect(GMAIL_HOST, args.gmail_user, "Gmail")
    typ, _ = gm.select(quote(GMAIL_LABEL), readonly=True)
    if typ != "OK":
        sys.exit(f"Cannot open Gmail label '{GMAIL_LABEL}'.")
    typ, data = gm.uid("SEARCH", None, "ALL")
    uids = data[0].split() if typ == "OK" and data and data[0] else []
    print(f"Gmail messages in label: {len(uids)}")
    if len(uids) in (1000, 2000, 5000, 10000) and not args.allow_capped:
        sys.exit(
            f"STOP: Gmail reports exactly {len(uids)} messages, which is one of Gmail's IMAP folder-size caps.\n"
            "The label has far more. In Gmail: Settings > See all settings > Forwarding and POP/IMAP >\n"
            "Folder Size Limits > 'Do not limit the number of messages in an IMAP folder', Save, then rerun.\n"
            "(Use --allow-capped to override.)")
    if args.limit and len(uids) > args.limit:
        step = len(uids) / args.limit
        uids = [uids[int(i * step)] for i in range(args.limit)]
        print(f"Test mode: checking an even sample of {len(uids)} across the label")

    f_ok = open(os.path.join(args.out, "verified_in_comcast.csv"), "w", newline="", encoding="utf-8")
    f_miss = open(os.path.join(args.out, "missing_from_comcast.csv"), "w", newline="", encoding="utf-8")
    f_none = open(os.path.join(args.out, "no_message_id.csv"), "w", newline="", encoding="utf-8")
    w_ok, w_miss, w_none = (csv.writer(f) for f in (f_ok, f_miss, f_none))
    for w in (w_ok, w_miss, w_none):
        w.writerow(["gmail_uid", "gm_msgid", "gm_thrid", "message_id"])

    n_ok = n_miss = n_none = 0
    done = 0
    for uid, mid, gmid, thr in fetch_headers(gm, uids, want_gm=True):
        row = [uid, gmid, thr, mid or ""]
        if not mid:
            w_none.writerow(row); n_none += 1
        elif mid in comcast_ids:
            w_ok.writerow(row); n_ok += 1
        else:
            w_miss.writerow(row); n_miss += 1
        done += 1
        if done % 5000 == 0:
            print(f"  compared {done}/{len(uids)}")
    gm.logout()
    for f in (f_ok, f_miss, f_none):
        f.close()

    summary = (
        f"Gmail label messages checked: {done}\n"
        f"  Verified present in Comcast : {n_ok}\n"
        f"  NOT found in Comcast (keep) : {n_miss}\n"
        f"  No Message-ID (keep)        : {n_none}\n"
        f"Comcast distinct Message-IDs  : {len(comcast_ids)}\n"
        f"Test mode (--limit)           : {args.limit or 'off'}\n"
    )
    with open(os.path.join(args.out, "summary.txt"), "w", encoding="utf-8") as f:
        f.write(summary)
    print("\n" + summary)
    print(f"Files written to {args.out}. Nothing was modified or deleted.")


if __name__ == "__main__":
    main()
