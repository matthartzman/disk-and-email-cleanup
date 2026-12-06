#!/usr/bin/env python3
"""
restore_gmail_export.py - put messages made by export_gmail_old_mail.py back into Gmail.

SAFE BY DEFAULT: with no --apply it is an offline check. It reads the export folder (mbox files + index.csv),
rebuilds each message exactly as Gmail first sent it, compares it with the SHA-256 recorded at export time,
and reports how many would be restored. It does not log in to Gmail.

WHAT --apply DOES (adds mail to Gmail; it never deletes anything anywhere):
  * Uploads each message with IMAP APPEND, keeping its original date and its read/starred flags.
  * Puts every restored message under one label (default "Restored from export") so you can find it, review it,
    or undo it (delete that label's messages) in one step.
  * Adds back the original user labels (for example "5-Personal/1-Finance & Taxes") and the Inbox label.
  * Writes restore_log.csv in the export folder, so a stopped run resumes without uploading anything twice.

BY DEFAULT only messages that --trash-verified moved to Trash are restored (the "trashed" column in index.csv).
Messages still in Gmail are skipped so you do not create duplicates. Use --include-untrashed to override.
If the Trash was already emptied, the messages are no longer in Gmail and this is the way back.

Gmail limits IMAP uploads (about 500 MB a day, from memory: confirm). The run stops at --max-mb (default 400);
run the same command again the next day to continue.

Selecting what to restore (all optional; they combine):
  --year 2019            only messages dated in that year
  --month 2019-06        only that month
  --label "5-Personal"   only messages that had a label equal to, or under, this label
  --limit 50             stop after this many (good for a first trial)

Typical use
  1. Check, offline:   python restore_gmail_export.py --out D:\\GmailExport --year 2019
  2. Try a few:        python restore_gmail_export.py --out D:\\GmailExport --gmail-user you@gmail.com --apply --limit 5
  3. Look in Gmail: label "Restored from export"; check dates, labels, attachments.
  4. Restore the rest: same command without --limit (repeat daily if it stops at the size cap).

Needs an app password (not your normal password). The GMAIL_PW environment variable is used if set.
STATUS: written 2026-11-13; the parsing and rebuilding are tested offline, the Gmail upload is NOT yet tested.
"""
import argparse
import base64
import csv
import datetime as dt
import getpass
import hashlib
import imaplib
import os
import re
import sys
import time

HOST = "imap.gmail.com"
LOG_FIELDS = ["gm_msgid", "new_uid", "restore_label", "labels_added", "status"]
SYSTEM_LABELS = {"\\inbox": "\\Inbox", "\\starred": "\\Starred", "\\important": "\\Important"}
# these are in the file as labels but are not user labels and are not re-applied by name
SKIP_LABELS = {"\\sent", "\\draft", "\\drafts", "\\spam", "\\trash"}


# ---------------------------------------------------------------- text helpers
def utf7_encode(s):
    """IMAP modified UTF-7 (for label/folder names that contain non-ASCII characters)."""
    out, buf = [], []

    def flush():
        if buf:
            b = "".join(buf).encode("utf-16-be")
            out.append("&" + base64.b64encode(b).decode().rstrip("=").replace("/", ",") + "-")
            buf.clear()
    for ch in s:
        if 0x20 <= ord(ch) <= 0x7e:
            flush()
            out.append("&-" if ch == "&" else ch)
        else:
            buf.append(ch)
    flush()
    return "".join(out)


def q(name):
    n = utf7_encode(name)
    return '"' + n.replace("\\", "\\\\").replace('"', '\\"') + '"'


# ---------------------------------------------------------------- reading the export
SEP = re.compile(rb"From MAILER-DAEMON [^\n]*\n")


def read_mbox(path):
    """Yield (gm_msgid, labels_text, raw_message_bytes) for every message in one export mbox file.
    Undoes exactly what export_gmail_old_mail.mbox_bytes did: drops the two added headers, removes the
    '>' protection in front of body lines that began with 'From ', and restores CRLF line endings."""
    with open(path, "rb") as f:
        data = f.read()
    starts = [m.start() for m in re.finditer(rb"(?m)^From MAILER-DAEMON [^\n]*\n", data)]
    starts.append(len(data))
    for a, b in zip(starts, starts[1:]):
        seg = data[a:b]
        seg = seg[seg.index(b"\n") + 1:]               # drop the 'From ' line
        if seg.endswith(b"\n\n"):
            seg = seg[:-1]                             # the blank separator added after each message
        m1 = re.match(rb"X-GM-MSGID: (\d+)\n", seg)
        if not m1:
            continue
        seg = seg[m1.end():]
        m2 = re.match(rb"X-Gmail-Labels: ([^\n]*)\n", seg)
        labels = m2.group(1).decode("utf-8", "replace") if m2 else ""
        if m2:
            seg = seg[m2.end():]
        seg = re.sub(rb"(?m)^>(>*From )", rb"\1", seg)
        raw = seg.replace(b"\n", b"\r\n")
        yield m1.group(1).decode(), labels, raw


def matches_hash(raw, want):
    """The export added a final newline if the message had none; accept the message with or without it."""
    if hashlib.sha256(raw).hexdigest() == want:
        return raw
    if raw.endswith(b"\r\n") and hashlib.sha256(raw[:-2]).hexdigest() == want:
        return raw[:-2]
    return None


def load_csv(path):
    if not os.path.exists(path):
        return []
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def wanted(row, args):
    d = row.get("date", "")
    if args.year and not d.startswith(args.year):
        return False
    if args.month and not d.startswith(args.month):
        return False
    if args.label:
        labs = row["labels"].split("|") if row["labels"] else []
        if not any(l == args.label or l.startswith(args.label + "/") for l in labs):
            return False
    if not args.include_untrashed and not row.get("trashed"):
        return False
    return True


def user_labels(labels_field):
    """Split the index 'labels' column into (user_labels, system_labels_to_add)."""
    user, sysl = [], []
    for l in (labels_field.split("|") if labels_field else []):
        low = l.lower()
        if low in SYSTEM_LABELS:
            sysl.append(SYSTEM_LABELS[low])
        elif low in SKIP_LABELS or l.startswith("\\"):
            continue
        elif l:
            user.append(l)
    return user, sysl


def flag_string(flags):
    keep = [f for f in flags.split() if f.lower() in ("\\seen", "\\flagged", "\\answered") ]
    return "(" + " ".join(keep) + ")"


# ---------------------------------------------------------------- Gmail
def login(user):
    pw = os.environ.get("GMAIL_PW") or getpass.getpass(f"Gmail app password for {user} (hidden; press Enter): ")
    print(f"Connecting to {HOST} ...", flush=True)
    imap = imaplib.IMAP4_SSL(HOST, 993, timeout=120)
    try:
        imap.login(user, pw.strip())
    except imaplib.IMAP4.error as e:
        sys.exit(f"Gmail login failed: {e}")
    imap._cred = (user, pw.strip())
    print("Gmail login OK.", flush=True)
    return imap


def select_restore_folder(imap, label):
    typ, _ = imap.select(q(label))
    if typ != "OK":
        typ, d = imap.create(q(label))
        if typ != "OK":
            sys.exit(f"Cannot create label {label!r}: {d}")
        typ, _ = imap.select(q(label))
        if typ != "OK":
            sys.exit(f"Cannot open label {label!r}.")


def reconnect(imap, label):
    user, pw = imap._cred
    print("  (reconnecting to Gmail ...)", flush=True)
    try:
        imap.shutdown()
    except Exception:
        pass
    new = imaplib.IMAP4_SSL(HOST, 993, timeout=120)
    new.login(user, pw)
    new._cred = (user, pw)
    select_restore_folder(new, label)
    return new


def add_labels(imap, uid, labels):
    if not labels:
        return True
    items = " ".join(l if l.startswith("\\") else q(l) for l in labels)
    typ, _ = imap.uid("STORE", uid, "+X-GM-LABELS", f"({items})")
    return typ == "OK"


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description="Restore messages from a Gmail export (see the file header).")
    ap.add_argument("--out", required=True, help="the export folder (has index.csv and mbox\\)")
    ap.add_argument("--gmail-user")
    ap.add_argument("--apply", action="store_true", help="upload to Gmail (default: offline check only)")
    ap.add_argument("--restore-label", default="Restored from export")
    ap.add_argument("--year")
    ap.add_argument("--month")
    ap.add_argument("--label")
    ap.add_argument("--limit", type=int, default=0)
    ap.add_argument("--max-mb", type=int, default=400, help="stop after this many MB uploaded per run (default 400)")
    ap.add_argument("--include-untrashed", action="store_true",
                    help="also restore messages that were never trashed (they may still be in Gmail: duplicates)")
    args = ap.parse_args()
    if args.apply and not args.gmail_user:
        ap.error("--gmail-user is required with --apply")

    idx = {r["gm_msgid"]: r for r in load_csv(os.path.join(args.out, "index.csv"))}
    if not idx:
        sys.exit(f"No index.csv in {args.out}.")
    log_path = os.path.join(args.out, "restore_log.csv")
    done = {r["gm_msgid"] for r in load_csv(log_path) if r["status"] == "restored"}
    mbox_dir = os.path.join(args.out, "mbox")
    files = sorted(f for f in os.listdir(mbox_dir) if f.endswith(".mbox"))

    stats = {"selected": 0, "already_restored": 0, "hash_mismatch": 0, "not_in_index": 0, "bytes": 0}
    imap = None
    log_f = None
    w = None
    if args.apply:
        imap = login(args.gmail_user)
        select_restore_folder(imap, args.restore_label)
        new_log = not os.path.exists(log_path) or os.path.getsize(log_path) == 0
        log_f = open(log_path, "a", newline="", encoding="utf-8")
        w = csv.DictWriter(log_f, fieldnames=LOG_FIELDS)
        if new_log:
            w.writeheader()
    limit_bytes = args.max_mb * 1048576
    n_ok = n_fail = 0
    stop = False
    try:
        for fn in files:
            if stop:
                break
            for gid, _labels_txt, raw in read_mbox(os.path.join(mbox_dir, fn)):
                row = idx.get(gid)
                if not row:
                    stats["not_in_index"] += 1
                    continue
                if not wanted(row, args):
                    continue
                if gid in done:
                    stats["already_restored"] += 1
                    continue
                good = matches_hash(raw, row["sha256"])
                if good is None:
                    stats["hash_mismatch"] += 1
                    print(f"  WARNING: {fn} message {gid} does not match its recorded checksum; skipped.")
                    continue
                stats["selected"] += 1
                if args.limit and stats["selected"] > args.limit:
                    stats["selected"] -= 1
                    stop = True
                    break
                if not args.apply:
                    stats["bytes"] += len(good)
                    continue
                if stats["bytes"] >= limit_bytes:
                    print(f"\nReached --max-mb {args.max_mb} MB for this run. Run the same command again later to continue.")
                    stats["selected"] -= 1
                    stop = True
                    break
                user, sysl = user_labels(row["labels"])
                when = dt.datetime.fromisoformat(row["date"]) if row.get("date") else None
                dtm = imaplib.Time2Internaldate(when.timetuple()) if when else None
                new_uid, status = "", "failed"
                for attempt in range(4):
                    try:
                        typ, d = imap.append(q(args.restore_label), flag_string(row.get("flags", "")), dtm, good)
                        if typ == "OK":
                            m = re.search(rb"APPENDUID \d+ (\d+)", b" ".join(x for x in d if isinstance(x, bytes)))
                            new_uid = m.group(1).decode() if m else ""
                            status = "restored"
                        break
                    except (imaplib.IMAP4.abort, OSError) as e:
                        print(f"  connection problem ({e}); retrying ...", flush=True)
                        time.sleep(3)
                        imap = reconnect(imap, args.restore_label)
                added = ""
                if status == "restored":
                    extra = user + sysl
                    if extra and new_uid:
                        if add_labels(imap, new_uid, extra):
                            added = "|".join(extra)
                        else:
                            status = "restored"      # message is in; labels could not all be added
                            added = "FAILED:" + "|".join(extra)
                    elif extra:
                        added = "NOUID:" + "|".join(extra)
                    n_ok += 1
                    stats["bytes"] += len(good)
                else:
                    n_fail += 1
                w.writerow({"gm_msgid": gid, "new_uid": new_uid, "restore_label": args.restore_label,
                            "labels_added": added, "status": status})
                log_f.flush()
                if (n_ok + n_fail) % 50 == 0:
                    print(f"  {n_ok} restored, {n_fail} failed ({round(stats['bytes'] / 1048576)} MB)", flush=True)
    finally:
        if log_f:
            log_f.close()
        if imap:
            try:
                imap.logout()
            except Exception:
                pass

    mb = round(stats["bytes"] / 1048576, 1)
    if args.apply:
        print(f"\nRestored {n_ok} messages ({mb} MB); failed {n_fail}; already restored earlier {stats['already_restored']}; "
              f"checksum mismatches {stats['hash_mismatch']}.")
        print(f"Look under the Gmail label \"{args.restore_label}\". Log: {log_path}")
        if any("FAILED:" in r.get("labels_added", "") or "NOUID:" in r.get("labels_added", "") for r in load_csv(log_path)):
            print("Some messages are restored but are missing some original labels; see labels_added in the log.")
    else:
        print(f"OFFLINE CHECK ONLY (nothing sent to Gmail): {stats['selected']} messages ({mb} MB) would be restored; "
              f"already restored {stats['already_restored']}; checksum mismatches {stats['hash_mismatch']}; "
              f"not in index {stats['not_in_index']}.")
        if not args.include_untrashed:
            print("Only messages marked trashed in index.csv are counted (use --include-untrashed to count all).")
        print("Add --gmail-user and --apply to upload.")


if __name__ == "__main__":
    main()
