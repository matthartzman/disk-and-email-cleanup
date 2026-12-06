#!/usr/bin/env python3
"""
setup_comcast_folders.py  --  build the Comcast folder tree over IMAP.

SAFE BY DESIGN
  * Default is a DRY RUN: it only prints what it WOULD do. Add --apply to act.
  * It only ever CREATEs, RENAMEs and SUBSCRIBEs folders. It never deletes a folder
    or a message. A rename moves the folder (and its messages) intact.
  * Before each rename it checks the source exists and the target does not, and
    compares message counts before and after.
  * Every change is written to a log file so renames can be reversed with --undo.
  * Folders that mirror Gmail labels (0 - Comcast email, 1 - Job Search 2024 (1),
    2 - Volunteer, 3 - Board Service, 99 - RedMane) are left completely untouched.

TARGET TREE (matches the OneDrive scheme; see "Email Folder and Rules Plan.md")
  5-Personal
      1-Finance & Taxes
      3-Family & Genealogy        <- renamed from "5 - Family-Personal"
      4-Health & Wellness
      5-Travel                    <- renamed from "4 - Travel" (children move with it)
      6-Home & Lifestyle
          Receipts                <- renamed from "Receipts"
  8-Inbox
      5-Respond
  9-Archive & System
      3-Newsletters & Notifications
      5-Legacy Archives

Passwords
  Prompted (hidden), or --visible, or the COMCAST_PW environment variable.
  Never written to disk or logged.

Usage
  python setup_comcast_folders.py --user <comcast address> --out {WORK}\\comcast_setup
  python setup_comcast_folders.py --user <comcast address> --out {WORK}\\comcast_setup --apply
  python setup_comcast_folders.py --user <comcast address> --out {WORK}\\comcast_setup --undo {WORK}\\comcast_setup\\changes.json --apply
"""
import argparse
import getpass
import imaplib
import json
import os
import re
import sys
import time

HOST = "imap.comcast.net"

# folders to create if they do not exist (parents first)
CREATE = [
    "5-Personal",
    "5-Personal/1-Finance & Taxes",
    "5-Personal/4-Health & Wellness",
    "5-Personal/6-Home & Lifestyle",
    "8-Inbox",
    "8-Inbox/5-Respond",
    "9-Archive & System",
    "9-Archive & System/3-Newsletters & Notifications",
    "9-Archive & System/5-Legacy Archives",
]

# (existing name, new name). Renames move the folder and its messages intact.
RENAMES = [
    ("5 - Family-Personal", "5-Personal/3-Family & Genealogy"),
    ("4 - Travel", "5-Personal/5-Travel"),
    ("Receipts", "5-Personal/6-Home & Lifestyle/Receipts"),
]

UNTOUCHED = [
    "0 - Comcast email", "1 - Job Search 2024 (1)", "2 - Volunteer",
    "3 - Board Service", "99 - RedMane",
]


def enc(name):
    """IMAP modified UTF-7 for the characters we use ('&' becomes '&-')."""
    return name.replace("&", "&-")


def dec(name):
    return name.replace("&-", "&")


def q(name):
    return '"' + enc(name).replace("\\", "\\\\").replace('"', '\\"') + '"'


def parse_list(line):
    m = re.match(rb'\((?P<flags>.*?)\) (?P<delim>"[^"]*"|NIL) (?P<name>.*)$', line)
    if not m:
        return None
    name = m.group("name").strip()
    if name.startswith(b'"') and name.endswith(b'"'):
        name = name[1:-1].replace(b'\\"', b'"').replace(b"\\\\", b"\\")
    delim = m.group("delim").decode().strip('"')
    return m.group("flags").decode(), delim, dec(name.decode("ascii", "replace"))


def list_folders(imap):
    typ, data = imap.list()
    if typ != "OK":
        sys.exit("Could not list folders.")
    out, delim = [], "/"
    for line in data:
        if not line:
            continue
        p = parse_list(line)
        if p:
            flags, delim, name = p
            out.append(name)
    return out, delim


def msg_count(imap, name):
    typ, data = imap.status(q(name), "(MESSAGES)")
    if typ != "OK" or not data or not data[0]:
        return None
    m = re.search(rb"MESSAGES (\d+)", data[0])
    return int(m.group(1)) if m else None


def connect(user, visible):
    pw = os.environ.get("COMCAST_PW")
    if pw:
        print("Using COMCAST_PW from the environment.")
    elif visible:
        pw = input(f"Comcast password for {user} (VISIBLE as you type): ")
    else:
        pw = getpass.getpass(f"Comcast password for {user} (hidden; type it and press Enter): ")
    print(f"Connecting to {HOST} ...", flush=True)
    imap = imaplib.IMAP4_SSL(HOST, 993, timeout=60)
    try:
        imap.login(user, pw.strip())
    except imaplib.IMAP4.error as e:
        sys.exit(f"Login failed: {e}")
    print("Login OK.", flush=True)
    return imap


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--user", required=True)
    ap.add_argument("--out", required=True, help="folder for the change log")
    ap.add_argument("--apply", action="store_true", help="actually make changes (default: dry run)")
    ap.add_argument("--undo", help="path to a changes.json; reverses its renames (needs --apply)")
    ap.add_argument("--visible", action="store_true", help="show password as you type")
    args = ap.parse_args()
    os.makedirs(args.out, exist_ok=True)

    imap = connect(args.user, args.visible)
    existing, delim = list_folders(imap)
    have = set(existing)
    print(f"Hierarchy delimiter: {delim!r}; {len(existing)} folders on the server.\n")

    def d(path):  # convert our '/' paths to the server delimiter
        return path.replace("/", delim)

    if args.undo:
        with open(args.undo, encoding="utf-8") as f:
            log = json.load(f)
        renames = [c for c in log["changes"] if c["op"] == "rename"]
        print(f"UNDO: reversing {len(renames)} rename(s). Created folders are left in place.")
        for c in reversed(renames):
            old, new = c["to"], c["from"]
            if old not in have:
                print(f"  skip: {old!r} not found"); continue
            if new in have:
                print(f"  skip: {new!r} already exists"); continue
            print(f"  {'RENAME' if args.apply else 'would rename'} {old!r} -> {new!r}")
            if args.apply:
                typ, resp = imap.rename(q(old), q(new))
                print("   ", typ, resp[0] if resp else "")
        imap.logout()
        return

    plan, changes = [], []

    # creates
    for path in CREATE:
        name = d(path)
        if name in have:
            plan.append(("exists", name, ""))
        else:
            plan.append(("create", name, ""))
    # renames
    for old, new in RENAMES:
        o, n = d(old), d(new)
        if o not in have:
            plan.append(("skip-missing-source", o, n))
        elif n in have:
            plan.append(("skip-target-exists", o, n))
        else:
            plan.append(("rename", o, n))

    print("PLAN" + ("" if args.apply else " (DRY RUN - nothing will change; add --apply to act)"))
    for op, a, b in plan:
        print(f"  {op:22} {a}" + (f"  ->  {b}" if b else ""))
    print("\nUntouched (mirror Gmail labels): " + ", ".join(u for u in UNTOUCHED if d(u) in have))

    if not args.apply:
        print("\nDry run complete. Re-run with --apply to make these changes.")
        imap.logout()
        return

    print("\nAPPLYING ...")
    # create parents first (CREATE list is already parent-first)
    for op, a, b in plan:
        if op == "create":
            typ, resp = imap.create(q(a))
            print(f"  create {a}: {typ}")
            if typ == "OK":
                changes.append({"op": "create", "name": a})
                have.add(a)
            time.sleep(0.3)
    # make sure parents of rename targets exist (6-Home & Lifestyle is in CREATE)
    for op, a, b in plan:
        if op == "rename":
            before = msg_count(imap, a)
            typ, resp = imap.rename(q(a), q(b))
            after = msg_count(imap, b)
            ok = typ == "OK" and before == after
            print(f"  rename {a} -> {b}: {typ}; messages before={before} after={after}"
                  + ("" if ok else "   <-- CHECK THIS ONE"))
            if typ == "OK":
                changes.append({"op": "rename", "from": a, "to": b, "before": before, "after": after})
            time.sleep(0.3)

    # subscribe so the folders show up in Outlook
    final, _ = list_folders(imap)
    for name in final:
        if name.startswith(("5-Personal", "8-Inbox", "9-Archive & System")):
            imap.subscribe(q(name))

    logp = os.path.join(args.out, "changes.json")
    with open(logp, "w", encoding="utf-8") as f:
        json.dump({"user": args.user, "changes": changes}, f, indent=2)
    print(f"\nChange log written to {logp}")
    print("Final folders under the new roots:")
    for name in sorted(final):
        if name.startswith(("5-Personal", "8-Inbox", "9-Archive & System")):
            print("   ", name)
    imap.logout()
    print("\nDone. Nothing was deleted. Restart Outlook (or wait a minute) to see the new folders.")


if __name__ == "__main__":
    main()
