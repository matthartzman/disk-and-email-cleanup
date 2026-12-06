#!/usr/bin/env python3
"""
export_gmail_old_mail.py  --  export old Gmail to local .mbox files, verify, and (only on
your explicit command) move the exported messages to Gmail's Trash to free space.

DEFAULT CUTOFF: everything received BEFORE 2024-01-01 (change with --before YYYY-MM-DD).

THE FOUR STEPS (each is a separate run; nothing is ever deleted until step 4)
  1. DRY RUN (default)   counts and sizes by year and by label. Reads Gmail, writes nothing but
                         two small CSVs. Run this first and decide whether it is worth it.
  2. --apply             exports messages to <out>\\mbox\\YYYY-MM.mbox plus <out>\\index.csv.
                         Read-only on Gmail. Resumable: run it again and it carries on.
                         Stops after --max-mb (default 2000 MB) because Gmail limits IMAP
                         downloads to roughly 2.5 GB a day. Run again the next day.
  3. --verify            re-reads every mbox file and checks every exported message is in it.
                         Works offline (no Gmail login). Writes <out>\\verified.json.
  4. --trash-verified    moves the verified messages to Gmail's TRASH (recoverable for 30 days).
                         Needs the verify step done, --second-copy-made, and you typing
                         TRASH <count>. It never empties the Trash; you do that in Gmail to
                         actually free the space.

EACH MESSAGE IS STORED with two extra header lines at the top: X-GM-MSGID (Gmail's unique id)
and X-Gmail-Labels (its labels, same idea as Google Takeout). The original bytes are otherwise
unchanged except for mbox "From " escaping and CRLF -> LF. index.csv also records labels, flags,
dates, sizes and a SHA-256 of the original message, so a restore script can put messages back
with their original dates, labels and read/unread state (not written yet).

IMPORTANT BEFORE STEP 4
  * Keep TWO copies of the export folder (for example an external drive plus a second drive or
    cheap cloud storage). Do NOT rely on OneDrive alone, and do not export into OneDrive: it
    would sync many GB to every device.
  * Messages carrying the label you pass with --exclude-label (repeatable) are skipped. The
    Comcast archive label "9-Archive & System/5-Legacy Archives/Comcast Mail (legacy)" is part
    of Gmail's old mail. If you want it to STAY in Gmail, exclude it. The dry run shows how much
    of the old mail is in it.
  * [Gmail]/All Mail excludes Spam and Trash, which is what we want.

Passwords: prompted (hidden), or --visible, or the GMAIL_PW environment variable (Gmail needs
an app password). Never written to disk.

Usage (examples)
  python export_gmail_old_mail.py --gmail-user <gmail address> --out D:\\GmailExport
  python export_gmail_old_mail.py --gmail-user ... --out D:\\GmailExport --apply
  python export_gmail_old_mail.py --out D:\\GmailExport --verify
  python export_gmail_old_mail.py --gmail-user ... --out D:\\GmailExport --trash-verified --second-copy-made
"""
import argparse
import base64
import csv
import datetime as dt
import getpass
import hashlib
import imaplib
import json
import mailbox
import os
import re
import sys
import time
from collections import defaultdict

imaplib._MAXLINE = 100_000_000

HOST = "imap.gmail.com"
ALL_MAIL = "[Gmail]/All Mail"
META_BATCH = 500
BODY_MAX_COUNT = 25
BODY_MAX_BYTES = 20 * 1024 * 1024
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
INDEX_FIELDS = ["gm_msgid", "uidvalidity", "uid", "message_id", "date", "size", "flags", "labels",
                "mbox_file", "sha256", "trashed"]


def q(n):
    return '"' + n.replace("\\", "\\\\").replace('"', '\\"') + '"'


# ---------------------------------------------------------------- connection
def _login(user, pw, quiet=False):
    if not quiet:
        print(f"Connecting to {HOST} ...", flush=True)
    imap = imaplib.IMAP4_SSL(HOST, 993, timeout=120)
    try:
        imap.login(user, pw)
    except imaplib.IMAP4.error as e:
        sys.exit(f"Gmail login failed: {e}")
    if not quiet:
        print("Gmail login OK.", flush=True)
    imap._cred = (user, pw)
    return imap


def connect(user, visible):
    pw = os.environ.get("GMAIL_PW")
    if pw:
        print("Using GMAIL_PW from the environment.")
    elif visible:
        pw = input(f"Gmail app password for {user} (VISIBLE as you type): ")
    else:
        pw = getpass.getpass(f"Gmail app password for {user} (hidden; type it and press Enter): ")
    return _login(user, pw.strip())


def live(imap, force=False):
    """Working connection: same one if NOOP answers, else a fresh login. Folder must be re-selected."""
    if not force:
        try:
            imap.noop()
            return imap
        except (imaplib.IMAP4.abort, imaplib.IMAP4.error, OSError):
            pass
    user, pw = imap._cred
    print("  (reconnecting to Gmail ...)", flush=True)
    try:
        imap.shutdown()
    except Exception:
        pass
    return _login(user, pw, quiet=True)


def open_all_mail(imap, readonly):
    typ, _ = imap.select(q(ALL_MAIL), readonly=readonly)
    if typ != "OK":
        sys.exit(f"Cannot open {ALL_MAIL}.")
    typ, d = imap.response("UIDVALIDITY")
    return (d[0].decode() if d and d[0] else "")


# ---------------------------------------------------------------- parsing helpers
def utf7_decode(s):
    def rep(m):
        t = m.group(1)
        if t == "":
            return "&"
        b = t.replace(",", "/")
        b += "=" * (-len(b) % 4)
        try:
            return base64.b64decode(b).decode("utf-16-be")
        except Exception:
            return m.group(0)
    return re.sub(r"&([A-Za-z0-9+,]*)-", rep, s)


def parse_labels(blob):
    key = b"X-GM-LABELS ("
    i = blob.find(key)
    if i < 0:
        return []
    i += len(key)
    labels, cur, inq, esc, have = [], bytearray(), False, False, False
    while i < len(blob):
        c = blob[i:i + 1]
        if inq:
            if esc:
                cur += c; esc = False
            elif c == b"\\":
                esc = True
            elif c == b'"':
                inq = False
            else:
                cur += c
        elif c == b'"':
            inq = True; have = True
        elif c == b" ":
            if have:
                labels.append(bytes(cur)); cur = bytearray(); have = False
        elif c == b")":
            if have:
                labels.append(bytes(cur))
            break
        else:
            cur += c; have = True
        i += 1
    return [utf7_decode(x.decode("utf-8", "replace")) for x in labels]


def when_of(blob):
    tt = imaplib.Internaldate2tuple(blob)
    return dt.datetime(*tt[:6]) if tt else None


def before_str(d):
    return f"{d.day:02d}-{MONTHS[d.month - 1]}-{d.year}"


def excluded(labels, excl):
    for lab in labels:
        for e in excl:
            if lab == e or lab.startswith(e + "/"):
                return True
    return False


def search_before(imap, d):
    typ, data = imap.uid("SEARCH", None, "BEFORE", before_str(d))
    return data[0].split() if typ == "OK" and data and data[0] else []


def fetch_meta(imap, uids):
    """Yield dicts: uid, size, when, labels (no message bodies)."""
    items = "(UID RFC822.SIZE INTERNALDATE X-GM-LABELS)"
    for i in range(0, len(uids), META_BATCH):
        chunk = uids[i:i + META_BATCH]
        data = None
        for attempt in range(4):
            try:
                imap = live(imap, force=(attempt > 0))
                typ, data = imap.uid("FETCH", b",".join(chunk).decode(), items)
                break
            except (imaplib.IMAP4.abort, OSError):
                time.sleep(3)
        else:
            sys.exit("Repeated connection errors; nothing was changed. Run again.")
        if typ != "OK":
            continue
        for part in data:
            blob = part[0] + b" " + part[1] if isinstance(part, tuple) else part
            if not isinstance(blob, bytes):
                continue
            u = re.search(rb"UID (\d+)", blob)
            if not u:
                continue
            s = re.search(rb"RFC822\.SIZE (\d+)", blob)
            yield {"uid": u.group(1).decode(), "size": int(s.group(1)) if s else 0,
                   "when": when_of(blob), "labels": parse_labels(blob)}


# ---------------------------------------------------------------- dry run
def do_dry_run(gm, args, before, excl):
    open_all_mail(gm, True)
    uids = search_before(gm, before)
    print(f"Messages received before {before}: {len(uids)}. Reading sizes and labels ...", flush=True)
    by_year = defaultdict(lambda: [0, 0])
    by_label = defaultdict(lambda: [0, 0])
    tot_n = tot_b = ex_n = ex_b = big_n = big_b = 0
    done = 0
    for m in fetch_meta(gm, uids):
        done += 1
        if excluded(m["labels"], excl):
            ex_n += 1; ex_b += m["size"]
        else:
            tot_n += 1; tot_b += m["size"]
            y = m["when"].year if m["when"] else 0
            by_year[y][0] += 1; by_year[y][1] += m["size"]
            if m["size"] > 10 * 1048576:
                big_n += 1; big_b += m["size"]
        for lab in m["labels"]:
            by_label[lab][0] += 1; by_label[lab][1] += m["size"]
        if done % 5000 == 0:
            print(f"  {done}/{len(uids)}", flush=True)
    mb = lambda b: round(b / 1048576, 1)
    os.makedirs(args.out, exist_ok=True)
    with open(os.path.join(args.out, "dryrun_by_year.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f); w.writerow(["year", "messages", "mb"])
        for y in sorted(by_year):
            w.writerow([y, by_year[y][0], mb(by_year[y][1])])
    with open(os.path.join(args.out, "dryrun_by_label.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f); w.writerow(["label", "messages", "mb"])
        for lab, (n, b) in sorted(by_label.items(), key=lambda kv: -kv[1][1]):
            w.writerow([lab, n, mb(b)])
    print(f"\nWould export (before {before}): {tot_n} messages, {mb(tot_b)} MB ({round(tot_b / 1073741824, 2)} GB)")
    print(f"  of which over 10 MB: {big_n} messages, {mb(big_b)} MB")
    if excl:
        print(f"Excluded by --exclude-label {excl}: {ex_n} messages, {mb(ex_b)} MB (stay in Gmail)")
    print("\nBy year:")
    for y in sorted(by_year):
        print(f"  {y}: {by_year[y][0]:7} messages  {mb(by_year[y][1]):9} MB")
    print("\nLargest labels by size (a message can have several labels):")
    for lab, (n, b) in sorted(by_label.items(), key=lambda kv: -kv[1][1])[:20]:
        print(f"  {mb(b):9} MB  {n:7} msgs  {lab}")
    print(f"\nCSVs written to {args.out}. Nothing was exported or changed. Add --apply to export.")


# ---------------------------------------------------------------- export
def load_index(path):
    rows = []
    if os.path.exists(path):
        with open(path, newline="", encoding="utf-8") as f:
            rows = list(csv.DictReader(f))
    return rows


def write_index(path, rows):
    tmp = path + ".tmp"
    with open(tmp, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=INDEX_FIELDS)
        w.writeheader()
        w.writerows(rows)
    os.replace(tmp, path)


def mbox_bytes(raw, labels, gmid, when):
    body = raw.replace(b"\r\n", b"\n")
    if not body.endswith(b"\n"):
        body += b"\n"
    body = re.sub(rb"(?m)^(>*From )", rb">\1", body)
    lab = ",".join(labels).replace("\r", " ").replace("\n", " ").encode("utf-8", "replace")
    hdr = b"X-GM-MSGID: " + gmid.encode() + b"\nX-Gmail-Labels: " + lab + b"\n"
    when = when or dt.datetime(1970, 1, 1)
    frm = b"From MAILER-DAEMON " + when.strftime("%a %b %d %H:%M:%S %Y").encode() + b"\n"
    return frm + hdr + body + b"\n"


def parse_body_fetch(data):
    """Yield (blob_with_metadata, raw_bytes) for each message in a FETCH BODY.PEEK[] response."""
    i = 0
    while i < len(data):
        part = data[i]
        if isinstance(part, tuple):
            meta, raw = part
            tail = data[i + 1] if i + 1 < len(data) and isinstance(data[i + 1], bytes) else b""
            yield meta + b" " + tail, raw
            i += 2 if tail else 1
        else:
            i += 1


def do_export(gm, args, before, excl):
    os.makedirs(os.path.join(args.out, "mbox"), exist_ok=True)
    idx_path = os.path.join(args.out, "index.csv")
    rows = load_index(idx_path)
    uv = open_all_mail(gm, True)
    have = {(r["uidvalidity"], r["uid"]) for r in rows}
    uids = search_before(gm, before)
    pending = [u for u in uids if (uv, u.decode()) not in have]
    print(f"Before {before}: {len(uids)} messages in Gmail; {len(uids) - len(pending)} already exported; "
          f"{len(pending)} to examine.", flush=True)

    # metadata pass: labels (for exclusions) and sizes (to batch the downloads)
    todo = []
    skipped_ex = 0
    for m in fetch_meta(gm, pending):
        if excluded(m["labels"], excl):
            skipped_ex += 1
        else:
            todo.append(m)
    gm = live(gm); open_all_mail(gm, True)
    print(f"{len(todo)} to export; {skipped_ex} skipped by --exclude-label.", flush=True)

    limit = args.max_mb * 1048576
    got_bytes = got_n = 0
    f_idx = open(idx_path, "a", newline="", encoding="utf-8")
    w = csv.DictWriter(f_idx, fieldnames=INDEX_FIELDS)
    if os.path.getsize(idx_path) == 0:
        w.writeheader()
    handles = {}
    try:
        i = 0
        while i < len(todo):
            if got_bytes >= limit:
                print(f"\nReached --max-mb {args.max_mb} MB for this run (Gmail limits daily IMAP downloads). "
                      "Run the same command again later (tomorrow) to continue.")
                break
            batch, size = [], 0
            while i < len(todo) and len(batch) < BODY_MAX_COUNT and (not batch or size + todo[i]["size"] <= BODY_MAX_BYTES):
                batch.append(todo[i]); size += todo[i]["size"]; i += 1
            data = None
            for attempt in range(4):
                try:
                    gm = live(gm, force=(attempt > 0))
                    if attempt > 0:
                        open_all_mail(gm, True)
                    typ, data = gm.uid("FETCH", ",".join(m["uid"] for m in batch),
                                       "(UID X-GM-MSGID FLAGS INTERNALDATE X-GM-LABELS BODY.PEEK[])")
                    if typ == "OK":
                        break
                except (imaplib.IMAP4.abort, OSError) as e:
                    print(f"  connection problem ({e}); retrying ...", flush=True)
                    time.sleep(3)
            else:
                sys.exit("Repeated errors; progress so far is saved. Run again to resume.")
            for blob, raw in parse_body_fetch(data):
                u = re.search(rb"UID (\d+)", blob)
                g = re.search(rb"X-GM-MSGID (\d+)", blob)
                if not (u and g and raw):
                    continue
                labels = parse_labels(blob)
                when = when_of(blob)
                fl = re.search(rb"FLAGS \(([^)]*)\)", blob)
                flags = fl.group(1).decode() if fl else ""
                mid = re.search(rb"(?im)^message-id:\s*(<[^>\r\n]+>)", raw[:50000])
                ym = when.strftime("%Y-%m") if when else "unknown"
                fname = f"mbox/{ym}.mbox"
                fh = handles.get(fname)
                if fh is None:
                    fh = handles[fname] = open(os.path.join(args.out, fname), "ab")
                fh.write(mbox_bytes(raw, labels, g.group(1).decode(), when))
                w.writerow({"gm_msgid": g.group(1).decode(), "uidvalidity": uv, "uid": u.group(1).decode(),
                            "message_id": mid.group(1).decode("ascii", "replace") if mid else "",
                            "date": when.isoformat() if when else "", "size": len(raw), "flags": flags,
                            "labels": "|".join(labels), "mbox_file": fname,
                            "sha256": hashlib.sha256(raw).hexdigest(), "trashed": ""})
                got_bytes += len(raw); got_n += 1
            for fh in handles.values():
                fh.flush(); os.fsync(fh.fileno())
            f_idx.flush(); os.fsync(f_idx.fileno())
            print(f"  exported {got_n} messages ({round(got_bytes / 1048576)} MB) this run", flush=True)
    finally:
        for fh in handles.values():
            fh.close()
        f_idx.close()
    remaining = len(todo) - got_n
    print(f"\nExported {got_n} messages ({round(got_bytes / 1048576)} MB) this run. Still to export: {max(remaining, 0)}.")
    print(f"Files: {os.path.join(args.out, 'mbox')}  and  {idx_path}")
    print("Nothing was changed in Gmail. When everything is exported, run --verify.")


# ---------------------------------------------------------------- verify (offline)
def do_verify(args):
    idx_path = os.path.join(args.out, "index.csv")
    rows = load_index(idx_path)
    if not rows:
        sys.exit("index.csv is empty or missing. Run --apply first.")
    by_file = defaultdict(set)
    for r in rows:
        by_file[r["mbox_file"]].add(r["gm_msgid"])
    bad = 0
    total = 0
    for fname, want in sorted(by_file.items()):
        path = os.path.join(args.out, fname)
        if not os.path.exists(path):
            print(f"  MISSING FILE {fname} ({len(want)} messages)"); bad += len(want); continue
        found = set()
        for msg in mailbox.mbox(path, create=False):
            gid = msg.get("X-GM-MSGID")
            if gid:
                found.add(gid.strip())
        missing = want - found
        total += len(want) - len(missing)
        if missing:
            bad += len(missing)
            print(f"  {fname}: {len(missing)} of {len(want)} NOT found in file")
        else:
            print(f"  {fname}: {len(want)} OK")
    print(f"\nVerified {total} of {len(rows)} indexed messages present in the mbox files; problems: {bad}.")
    if bad == 0:
        with open(os.path.join(args.out, "verified.json"), "w", encoding="utf-8") as f:
            json.dump({"verified": total, "rows": len(rows), "time": dt.datetime.now().isoformat()}, f)
        print("verified.json written. Make a SECOND copy of the export folder before using --trash-verified.")
    else:
        sys.exit("Verification FAILED. Do not trash anything. Re-run --apply or investigate.")


# ---------------------------------------------------------------- trash (Gmail)
def do_trash(gm, args):
    idx_path = os.path.join(args.out, "index.csv")
    ver_path = os.path.join(args.out, "verified.json")
    if not os.path.exists(ver_path):
        sys.exit("No verified.json. Run --verify first (and it must pass).")
    rows = load_index(idx_path)
    with open(ver_path, encoding="utf-8") as f:
        ver = json.load(f)
    if ver.get("rows") != len(rows):
        sys.exit("index.csv changed since --verify. Run --verify again.")
    if not args.second_copy_made:
        sys.exit("Add --second-copy-made to confirm you have a SECOND copy of the export folder.")
    uv = open_all_mail(gm, False)
    todo = [r for r in rows if not r["trashed"] and r["uidvalidity"] == uv]
    stale = [r for r in rows if not r["trashed"] and r["uidvalidity"] != uv]
    if stale:
        print(f"{len(stale)} rows have a different UIDVALIDITY (Gmail folder was rebuilt); they are skipped.")
    # re-check each message still has the same X-GM-MSGID at that UID
    ok = []
    for i in range(0, len(todo), 500):
        chunk = todo[i:i + 500]
        gm = live(gm); open_all_mail(gm, False)
        typ, data = gm.uid("FETCH", ",".join(r["uid"] for r in chunk), "(UID X-GM-MSGID)")
        cur = {}
        for part in data or []:
            blob = part if isinstance(part, bytes) else (part[0] if isinstance(part, tuple) else b"")
            u = re.search(rb"UID (\d+)", blob); g = re.search(rb"X-GM-MSGID (\d+)", blob)
            if u and g:
                cur[u.group(1).decode()] = g.group(1).decode()
        ok += [r for r in chunk if cur.get(r["uid"]) == r["gm_msgid"]]
    print(f"{len(ok)} of {len(todo)} exported messages are still in Gmail with matching ids.")
    if not ok:
        return
    phrase = f"TRASH {len(ok)}"
    print(f"\nThis moves {len(ok)} messages to Gmail's TRASH (recoverable for 30 days; storage is freed only when the Trash is emptied).")
    print("Your verified export is the only other copy. Confirm you have a second copy of it.")
    if input(f"Type exactly '{phrase}' to continue, anything else cancels: ").strip() != phrase:
        print("Cancelled. Nothing was changed."); return
    done = set()
    for i in range(0, len(ok), 200):
        chunk = ok[i:i + 200]
        gm = live(gm); open_all_mail(gm, False)
        typ, _ = gm.uid("STORE", ",".join(r["uid"] for r in chunk), "+X-GM-LABELS", "(\\Trash)")
        if typ == "OK":
            done.update(r["gm_msgid"] for r in chunk)
        print(f"  trashed {len(done)}/{len(ok)}", flush=True)
    for r in rows:
        if r["gm_msgid"] in done:
            r["trashed"] = "yes"
    write_index(idx_path, rows)
    print(f"\nMoved {len(done)} messages to Trash. They stay recoverable for 30 days. Empty the Trash in Gmail to free the space.")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--gmail-user")
    ap.add_argument("--out", required=True, help="export folder (NOT inside OneDrive; keep two copies)")
    ap.add_argument("--before", default="2024-01-01", help="export mail received before this date (default 2024-01-01)")
    ap.add_argument("--exclude-label", action="append", default=[],
                    help="skip messages with this Gmail label or any sub-label (repeatable)")
    ap.add_argument("--max-mb", type=int, default=2000, help="stop after this many MB per run (default 2000)")
    ap.add_argument("--apply", action="store_true", help="export messages to local mbox files")
    ap.add_argument("--verify", action="store_true", help="offline check of the exported files")
    ap.add_argument("--trash-verified", action="store_true", help="move verified messages to Gmail Trash")
    ap.add_argument("--second-copy-made", action="store_true", help="confirm a second copy of the export exists")
    ap.add_argument("--visible", action="store_true")
    args = ap.parse_args()
    before = dt.date.fromisoformat(args.before)
    excl = [e for e in args.exclude_label]

    if args.verify:
        do_verify(args)
        return
    if not args.gmail_user:
        ap.error("--gmail-user is required")
    if "onedrive" in os.path.abspath(args.out).lower():
        print("WARNING: --out is inside OneDrive. A large export will sync everywhere and fill your quota.")
    gm = connect(args.gmail_user, args.visible)
    if args.trash_verified:
        do_trash(gm, args)
    elif args.apply:
        do_export(gm, args, before, excl)
    else:
        do_dry_run(gm, args, before, excl)


if __name__ == "__main__":
    main()
