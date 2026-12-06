#!/usr/bin/env python3
"""
archive_comcast_to_gmail.py  --  monthly Comcast -> Gmail archive.

WHAT IT DOES
  1. Reads the KEEPER folders on Comcast: everything under 5-Personal/ plus Sent
     (add --include-inbox to also consider the Inbox).
  2. Picks messages older than --min-age days (default 90).
  3. Skips any message whose Message-ID is already anywhere in Gmail ([Gmail]/All Mail).
  4. COPIES the rest into Gmail under
         9-Archive & System/5-Legacy Archives/Comcast Mail (legacy)/<same folder path>
     keeping each message's date and read/unread flag.
  5. VERIFIES by re-reading Gmail, then writes archive_report.csv.

SAFETY
  * Default is a DRY RUN. Nothing is copied until you add --apply.
  * The copy step NEVER deletes or changes anything on Comcast.
  * Removing messages from Comcast is a separate mode (--remove-confirmed) that
    re-checks every message in Gmail first and needs you to type a confirmation.
  * Passwords: prompted (hidden), or --visible, or COMCAST_PW / GMAIL_PW env vars.
    Never written to disk. Gmail needs an app password.

JUNK FILTERS (mainly for --include-inbox)
  --skip-bulk              do not copy bulk mail (has a List-Unsubscribe header, or
                           Precedence: bulk/list/junk)
  --skip-domains a.com,b.com   do not copy mail from these sender domains (matches the
                           domain and its subdomains; an entry containing '@' matches
                           that exact address)
  --skip-domains-file F    same, one entry per line (# comments allowed)
  --keep-senders-file F    senders that are NEVER skipped or removed as junk (overrides the skip options)
  Skipped messages are NOT copied; they are listed in archive_report.csv as
  skipped_bulk / skipped_domain.

REMOVING FROM COMCAST (two separate, confirmed modes; both only ever touch Comcast)
  --remove-confirmed   removes messages the report shows are safely in Gmail.
                       Type  DELETE <count>  to proceed.
  --remove-junk        removes the messages the report lists as skipped_bulk /
                       skipped_domain. These are NOT archived anywhere, so this is
                       PERMANENT. You must pass the same --skip-bulk / --skip-domains
                       flags as the run that made the report; every message is
                       re-checked (UIDVALIDITY, Message-ID and junk classification)
                       just before deletion. Type  DELETE JUNK <count>  to proceed.

USAGE
  python archive_comcast_to_gmail.py --comcast-user <comcast address> --gmail-user <gmail address> --out {WORK}\\archive_run
  ... add --apply to copy;  --max 500 for a small first run;  --min-age 30 to change age
  python archive_comcast_to_gmail.py ... --out {WORK}\\archive_run --remove-confirmed
  python archive_comcast_to_gmail.py --comcast-user ... --out {WORK}\\archive_run --include-inbox --skip-bulk --skip-domains-file {WORK}\\noise.txt --remove-junk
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

# Gmail All Mail returns a single huge SEARCH line; imaplib's default 1,000,000-byte cap rejects it.
imaplib._MAXLINE = 100_000_000

COMCAST_HOST = "imap.comcast.net"
GMAIL_HOST = "imap.gmail.com"
GMAIL_ALL = "[Gmail]/All Mail"
GMAIL_BASE = "9-Archive & System/5-Legacy Archives/Comcast Mail (legacy)"
KEEPER_ROOT = "5-Personal"
KEEPER_EXTRA = ["Sent"]
BATCH = 400
MSGID_RE = re.compile(rb"<([^<>\s]+)>")
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def enc(n): return n.replace("&", "&-")
def dec(n): return n.replace("&-", "&")
def q(n): return '"' + enc(n).replace("\\", "\\\\").replace('"', '\\"') + '"'


def norm(raw):
    if not raw:
        return None
    m = MSGID_RE.search(raw)
    if m:
        return m.group(1).decode("ascii", "replace").strip().lower()
    s = raw.decode("ascii", "replace").split(":", 1)[-1].strip().strip("<>").lower()
    return s or None


def connect(host, user, label, visible):
    pw = os.environ.get(f"{label.upper()}_PW")
    if pw:
        print(f"Using {label.upper()}_PW from the environment.")
    elif visible:
        pw = input(f"{label} password for {user} (VISIBLE as you type): ")
    else:
        pw = getpass.getpass(f"{label} password for {user} (hidden; type it and press Enter): ")
    return _login(host, user, pw.strip(), label)


def _login(host, user, pw, label, quiet=False):
    if not quiet:
        print(f"Connecting to {host} ...", flush=True)
    imap = imaplib.IMAP4_SSL(host, 993, timeout=120)
    try:
        imap.login(user, pw)
    except imaplib.IMAP4.error as e:
        sys.exit(f"{label} login failed: {e}")
    if not quiet:
        print(f"{label} login OK.", flush=True)
    imap._cred = (host, user, pw, label)   # kept in memory only, so we can reconnect after an idle timeout
    return imap


def live(imap, force=False):
    """Return a working connection: the same one if it answers NOOP, else a fresh login.
    The selected folder is lost on reconnect, so callers must select again."""
    if not force:
        try:
            imap.noop()
            return imap
        except (imaplib.IMAP4.abort, imaplib.IMAP4.error, OSError):
            pass
    host, user, pw, label = imap._cred
    print(f"  (reconnecting to {label} ...)", flush=True)
    try:
        imap.shutdown()
    except Exception:
        pass
    return _login(host, user, pw, label, quiet=True)


def list_folders(imap):
    typ, data = imap.list()
    if typ != "OK":
        sys.exit("Could not list folders.")
    out = []
    for line in data:
        if not line:
            continue
        m = re.match(rb'\((?P<f>.*?)\) (?P<d>"[^"]*"|NIL) (?P<n>.*)$', line)
        if not m:
            continue
        name = m.group("n").strip()
        if name.startswith(b'"') and name.endswith(b'"'):
            name = name[1:-1].replace(b'\\"', b'"').replace(b"\\\\", b"\\")
        flags = m.group("f").decode()
        if "\\Noselect" in flags or "\\NonExistent" in flags:
            continue
        out.append(dec(name.decode("ascii", "replace")))
    return out


def fetch_msgids(imap, uids):
    """Return {uid(str): message-id or None}."""
    res = {}
    for i in range(0, len(uids), BATCH):
        chunk = uids[i:i + BATCH]
        for attempt in range(3):
            try:
                typ, data = imap.uid("FETCH", b",".join(chunk).decode(),
                                     "(UID BODY.PEEK[HEADER.FIELDS (MESSAGE-ID)])")
                break
            except (imaplib.IMAP4.abort, OSError):
                if attempt == 2:
                    raise
                time.sleep(3)
        if typ != "OK":
            continue
        for part in data:
            if isinstance(part, tuple):
                u = re.search(rb"UID (\d+)", part[0])
                if u:
                    res[u.group(1).decode()] = norm(part[1])
    return res


def _hdr(v):
    if not v:
        return ""
    try:
        return str(email.header.make_header(email.header.decode_header(v)))
    except Exception:
        return str(v)


def fetch_meta(imap, uids):
    """Return {uid(str): (message-id or None, sender address, is_bulk)}."""
    res = {}
    items = "(UID RFC822.SIZE BODY.PEEK[HEADER.FIELDS (MESSAGE-ID FROM LIST-UNSUBSCRIBE PRECEDENCE)])"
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
            u = re.search(rb"UID (\d+)", part[0])
            if not u:
                continue
            msg = email.message_from_bytes(part[1])
            # same normalisation as fetch_msgids (which sees the whole "Message-ID: ..." line)
            mid = norm(b"Message-ID: " + " ".join(str(msg.get("Message-ID") or "").split()).encode("ascii", "replace"))
            _n, addr = email.utils.parseaddr(_hdr(msg.get("From", "")))
            prec = (msg.get("Precedence") or "").strip().lower()
            bulk = bool(msg.get("List-Unsubscribe")) or prec in ("bulk", "list", "junk")
            sz = re.search(rb"RFC822\.SIZE (\d+)", part[0])
            res[u.group(1).decode()] = (mid, (addr or "").lower(), bulk, int(sz.group(1)) if sz else 0)
    return res


def load_skip_domains(args):
    out = []
    if args.skip_domains:
        out += [x.strip().lower() for x in args.skip_domains.split(",") if x.strip()]
    if args.skip_domains_file:
        with open(args.skip_domains_file, encoding="utf-8") as f:
            for line in f:
                line = line.split("#", 1)[0].strip().lower()
                if line:
                    out.append(line)
    return out


KEEP = []   # sender addresses/domains that are never skipped (and so never removable as junk)


def load_keep(path):
    out = []
    if path:
        with open(path, encoding="utf-8") as f:
            for line in f:
                line = line.split("#", 1)[0].strip().lower()
                if line:
                    out.append(line)
    return out


def is_kept(addr):
    dom = addr.split("@")[-1] if "@" in addr else addr
    for k in KEEP:
        if "@" in k:
            if addr == k:
                return True
        elif dom == k or dom.endswith("." + k):
            return True
    return False


def classify(addr, bulk, skip_bulk, skip_domains):
    """Return 'skipped_domain', 'skipped_bulk' or None. Kept senders are never skipped."""
    if is_kept(addr):
        return None
    dom = addr.split("@")[-1] if "@" in addr else addr
    for d in skip_domains:
        if "@" in d:
            if addr == d:
                return "skipped_domain"
        elif dom == d or dom.endswith("." + d):
            return "skipped_domain"
    if skip_bulk and bulk:
        return "skipped_bulk"
    return None


def search_uids(imap, *criteria):
    typ, data = imap.uid("SEARCH", None, *criteria)
    return data[0].split() if typ == "OK" and data and data[0] else []


def gmail_all_ids(gm):
    typ, _ = gm.select(q(GMAIL_ALL), readonly=True)
    if typ != "OK":
        sys.exit(f"Cannot open {GMAIL_ALL} in Gmail.")
    uids = search_uids(gm, "ALL")
    print(f"Gmail All Mail: {len(uids)} messages; reading Message-IDs ...", flush=True)
    ids = set()
    for i in range(0, len(uids), 5000):
        for mid in fetch_msgids(gm, uids[i:i + 5000]).values():
            if mid:
                ids.add(mid)
        print(f"  {min(i + 5000, len(uids))}/{len(uids)}", flush=True)
    return ids


def before_date(days):
    d = dt.date.today() - dt.timedelta(days=days)
    return f"{d.day:02d}-{MONTHS[d.month - 1]}-{d.year}"


def keeper_folders(all_folders, include_inbox):
    out = [f for f in all_folders if f == KEEPER_ROOT or f.startswith(KEEPER_ROOT + "/")]
    out += [f for f in KEEPER_EXTRA if f in all_folders]
    if include_inbox and "INBOX" in all_folders:
        out.append("INBOX")
    return out


def target_name(folder):
    return GMAIL_BASE + "/" + folder


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--comcast-user", required=True)
    ap.add_argument("--gmail-user", default=None)
    ap.add_argument("--out", required=True)
    ap.add_argument("--min-age", type=int, default=90)
    ap.add_argument("--max", type=int, default=2000, help="max messages to copy per run")
    ap.add_argument("--include-inbox", action="store_true")
    ap.add_argument("--apply", action="store_true", help="actually copy (default: dry run)")
    ap.add_argument("--remove-confirmed", action="store_true",
                    help="remove from Comcast the messages archive_report.csv shows as verified in Gmail")
    ap.add_argument("--skip-bulk", action="store_true",
                    help="do not copy bulk mail (List-Unsubscribe / Precedence: bulk)")
    ap.add_argument("--skip-domains", help="comma-separated sender domains (or full addresses) not to copy")
    ap.add_argument("--skip-domains-file", help="file with one skip domain/address per line")
    ap.add_argument("--keep-senders-file",
                    help="file with sender domains/addresses that must NEVER be skipped or removed as junk "
                         "(overrides --skip-bulk and the skip lists)")
    ap.add_argument("--max-size-mb", type=float, default=0,
                    help="do not copy messages larger than this many MB; they stay on Comcast (reported as skipped_large)")
    ap.add_argument("--remove-junk", action="store_true",
                    help="PERMANENTLY remove report rows marked skipped_bulk/skipped_domain from Comcast "
                         "(not archived). Needs the same --skip-* flags as the run that made the report.")
    ap.add_argument("--visible", action="store_true")
    args = ap.parse_args()
    if not args.remove_junk and not args.gmail_user:
        ap.error("--gmail-user is required (except with --remove-junk)")
    os.makedirs(args.out, exist_ok=True)
    report_path = os.path.join(args.out, "archive_report.csv")
    skip_domains = load_skip_domains(args)
    KEEP[:] = load_keep(args.keep_senders_file)
    if KEEP:
        print(f"Keep list: {len(KEEP)} sender entries will never be skipped")

    if args.remove_junk:
        if not (args.skip_bulk or skip_domains):
            sys.exit("--remove-junk needs --skip-bulk and/or --skip-domains/--skip-domains-file "
                     "(the same ones used for the report).")
        cc = connect(COMCAST_HOST, args.comcast_user, "Comcast", args.visible)
        remove_junk(cc, report_path, args.skip_bulk, skip_domains)
        return

    cc = connect(COMCAST_HOST, args.comcast_user, "Comcast", args.visible)
    gm = connect(GMAIL_HOST, args.gmail_user, "Gmail", args.visible)

    if args.remove_confirmed:
        remove_confirmed(cc, gm, report_path)
        return

    folders = keeper_folders(list_folders(cc), args.include_inbox)
    cutoff = before_date(args.min_age)
    print(f"\nKeeper folders: {folders}\nCutoff: messages before {cutoff} ({args.min_age} days)\n")
    gmail_ids = gmail_all_ids(gm)

    rows, to_copy = [], []   # to_copy: (folder, uid, mid, uidvalidity)

    def scan_folder(cc, f):
        """Scan one Comcast folder. Returns (rows, to_copy, summary_line) or None if it cannot be opened."""
        typ, _ = cc.select(q(f), readonly=True)
        if typ != "OK":
            return None
        uv = ""
        typ, d = cc.response("UIDVALIDITY")
        if d and d[0]:
            uv = d[0].decode() if isinstance(d[0], bytes) else str(d[0])
        uids = search_uids(cc, "BEFORE", cutoff)
        meta = fetch_meta(cc, uids) if uids else {}
        r_rows, r_copy = [], []
        n_new = n_have = n_none = n_bulk = n_dom = n_big = 0
        for uid, (mid, addr, bulk, size) in meta.items():
            # junk filters apply to the Inbox only; keeper folders are never filtered
            skip = classify(addr, bulk, args.skip_bulk, skip_domains) if f == "INBOX" else None
            if args.max_size_mb and size > args.max_size_mb * 1048576 and not skip:
                # too big to copy: stays on Comcast (never eligible for removal)
                r_rows.append([f, uid, uv, mid or "", "skipped_large", ""]); n_big += 1
            elif skip:
                r_rows.append([f, uid, uv, mid or "", skip, ""])
                if skip == "skipped_bulk": n_bulk += 1
                else: n_dom += 1
            elif not mid:
                r_rows.append([f, uid, uv, "", "no_message_id", ""]); n_none += 1
            elif mid in gmail_ids:
                r_rows.append([f, uid, uv, mid, "already_in_gmail", ""]); n_have += 1
            else:
                r_copy.append((f, uid, mid, uv)); n_new += 1
        line = (f"  {f}: {len(uids)} old messages -> {n_new} to copy, {n_have} already in Gmail, "
                f"{n_none} no Message-ID, {n_bulk} skipped (bulk), {n_dom} skipped (domain), "
                f"{n_big} skipped (too large)")
        return r_rows, r_copy, line

    for f in folders:
        res = None
        for attempt in range(4):
            try:
                cc = live(cc, force=(attempt > 0))
                res = scan_folder(cc, f)
                break
            except (imaplib.IMAP4.abort, OSError) as e:
                print(f"  connection problem on {f} ({e}); retrying ...", flush=True)
                time.sleep(3)
        else:
            sys.exit(f"Giving up on {f} after repeated connection errors. Nothing was changed; just run again.")
        if res is None:
            print(f"  skip (cannot open): {f}")
            continue
        rows += res[0]; to_copy += res[1]
        print(res[2])

    print(f"\nTotal to copy: {len(to_copy)}" + (f" (limited to --max {args.max})" if len(to_copy) > args.max else ""))
    to_copy = to_copy[:args.max]

    if not args.apply:
        for f, uid, mid, uv in to_copy:
            rows.append([f, uid, uv, mid, "would_copy", ""])
        write_report(report_path, rows)
        print(f"\nDRY RUN: nothing copied. Report: {report_path}\nAdd --apply to copy.")
        return

    print("\nCOPYING ...")
    created, copied = set(), []
    by_folder = {}
    for f, uid, mid, uv in to_copy:
        by_folder.setdefault(f, []).append((uid, mid, uv))
    gm = live(gm)
    existing_gm = set(list_folders(gm))
    for f, items in by_folder.items():
        tgt = target_name(f)
        if tgt not in existing_gm and tgt not in created:
            typ, _ = gm.create(q(tgt))
            print(f"  create Gmail label {tgt}: {typ}")
            created.add(tgt)
        cc = live(cc)
        cc.select(q(f), readonly=True)
        for n, (uid, mid, uv) in enumerate(items, 1):
            typ = "ERR"
            for attempt in range(4):
                try:
                    typ, data = cc.uid("FETCH", uid, "(BODY.PEEK[] FLAGS INTERNALDATE)")
                    if typ != "OK" or not data or not isinstance(data[0], tuple):
                        typ = "FETCHFAIL"
                        break
                    meta, raw = data[0]
                    fl = re.search(rb"FLAGS \(([^)]*)\)", meta)
                    keep = [x for x in (fl.group(1).decode().split() if fl else [])
                            if x in ("\\Seen", "\\Flagged", "\\Answered", "\\Draft")]
                    when = imaplib.Internaldate2tuple(meta)
                    typ, _ = gm.append(q(tgt), "(" + " ".join(keep) + ")" if keep else None, when, raw)
                    break
                except (imaplib.IMAP4.abort, OSError) as e:
                    # dropped connection: reconnect both sides and retry this message
                    print(f"  connection problem ({e}); reconnecting ...", flush=True)
                    time.sleep(3)
                    cc = live(cc, force=True); cc.select(q(f), readonly=True)
                    gm = live(gm, force=True)
                except imaplib.IMAP4.error:
                    typ = "ERR"
                    break
            if typ == "FETCHFAIL":
                rows.append([f, uid, uv, mid, "failed_fetch", ""]); continue
            if typ == "OK":
                copied.append((f, uid, mid, uv, tgt))
            else:
                rows.append([f, uid, uv, mid, "failed_append", ""])
            if n % 100 == 0:
                print(f"  {f}: {n}/{len(items)}", flush=True)
        print(f"  {f}: done ({len(items)} attempted)")

    print("\nVERIFYING in Gmail ...")
    gm = live(gm)
    ok_ids = {}
    for tgt in sorted({c[4] for c in copied}):
        typ, _ = gm.select(q(tgt), readonly=True)
        ids = set()
        if typ == "OK":
            uids = search_uids(gm, "ALL")
            ids = {m for m in fetch_msgids(gm, uids).values() if m}
        ok_ids[tgt] = ids
    for f, uid, mid, uv, tgt in copied:
        rows.append([f, uid, uv, mid, "copied", "yes" if mid in ok_ids.get(tgt, set()) else "NO"])
    write_report(report_path, rows)
    n_ok = sum(1 for r in rows if r[4] == "copied" and r[5] == "yes")
    n_bad = sum(1 for r in rows if r[4] == "copied" and r[5] != "yes")
    n_fail = sum(1 for r in rows if r[4].startswith("failed"))
    print(f"\nCopied and verified: {n_ok}   Copied but NOT verified: {n_bad}   Failed: {n_fail}")
    print(f"Report: {report_path}\nNothing was changed or removed on Comcast.")


def write_report(path, rows):
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["comcast_folder", "comcast_uid", "uidvalidity", "message_id", "status", "verified_in_gmail"])
        w.writerows(rows)


def remove_confirmed(cc, gm, report_path):
    if not os.path.exists(report_path):
        sys.exit(f"No report at {report_path}. Run the copy step first.")
    with open(report_path, encoding="utf-8") as f:
        rows = list(csv.DictReader(f))
    elig = [r for r in rows if (r["status"] == "already_in_gmail") or
            (r["status"] == "copied" and r["verified_in_gmail"] == "yes")]
    print(f"{len(elig)} messages are listed as safely in Gmail. Re-checking each in Gmail now ...")
    gmail_ids = gmail_all_ids(gm)
    elig = [r for r in elig if r["message_id"] in gmail_ids]
    print(f"{len(elig)} confirmed present in Gmail right now.")
    if not elig:
        return
    phrase = f"DELETE {len(elig)}"
    print(f"\nThis will permanently remove these {len(elig)} messages from COMCAST (not Gmail).")
    ans = input(f"Type exactly '{phrase}' to continue, anything else cancels: ")
    if ans.strip() != phrase:
        print("Cancelled. Nothing was removed.")
        return
    by_folder = {}
    for r in elig:
        by_folder.setdefault(r["comcast_folder"], []).append(r)
    removed = 0
    for f, items in by_folder.items():
        typ, _ = cc.select(q(f))  # read-write
        if typ != "OK":
            print(f"  skip (cannot open): {f}"); continue
        typ, d = cc.response("UIDVALIDITY")
        uv = d[0].decode() if d and d[0] else ""
        if items[0]["uidvalidity"] and uv != items[0]["uidvalidity"]:
            print(f"  skip {f}: UIDVALIDITY changed, UIDs no longer trustworthy"); continue
        uids = [r["comcast_uid"].encode() for r in items]
        cur = fetch_msgids(cc, uids)
        safe = [r["comcast_uid"] for r in items if cur.get(r["comcast_uid"]) == r["message_id"]]
        for i in range(0, len(safe), 200):
            chunk = ",".join(safe[i:i + 200])
            cc.uid("STORE", chunk, "+FLAGS.SILENT", "(\\Deleted)")
        cc.expunge()
        removed += len(safe)
        print(f"  {f}: removed {len(safe)} of {len(items)}")
    print(f"\nDone. Removed {removed} messages from Comcast. They remain in Gmail.")


def remove_junk(cc, report_path, skip_bulk, skip_domains):
    """PERMANENTLY remove report rows marked skipped_* from Comcast. Nothing is archived."""
    if not os.path.exists(report_path):
        sys.exit(f"No report at {report_path}. Run the (dry-run or apply) step with the same --skip-* flags first.")
    with open(report_path, encoding="utf-8") as f:
        rows = [r for r in csv.DictReader(f) if r["status"] in ("skipped_bulk", "skipped_domain")]
    print(f"{len(rows)} messages are listed as junk in the report. Re-checking each on Comcast now ...")

    by_folder = {}
    for r in rows:
        if r["comcast_folder"] != "INBOX":
            continue  # junk removal is Inbox-only
        by_folder.setdefault(r["comcast_folder"], []).append(r)

    confirmed = {}   # folder -> list of uids that still qualify
    dom_count = {}
    for f, items in by_folder.items():
        typ, _ = cc.select(q(f), readonly=True)
        if typ != "OK":
            print(f"  skip (cannot open): {f}"); continue
        typ, d = cc.response("UIDVALIDITY")
        uv = d[0].decode() if d and d[0] else ""
        if items[0]["uidvalidity"] and uv != items[0]["uidvalidity"]:
            print(f"  skip {f}: UIDVALIDITY changed, UIDs no longer trustworthy"); continue
        cur = fetch_meta(cc, [r["comcast_uid"].encode() for r in items])
        ok = []
        for r in items:
            m = cur.get(r["comcast_uid"])
            if not m:
                continue
            mid, addr, bulk, _sz = m
            if r["message_id"] and mid != r["message_id"]:
                continue
            if not classify(addr, bulk, skip_bulk, skip_domains):
                continue
            ok.append(r["comcast_uid"])
            dom = addr.split("@")[-1]
            dom_count[dom] = dom_count.get(dom, 0) + 1
        confirmed[f] = ok
        print(f"  {f}: {len(ok)} of {len(items)} still qualify")

    total = sum(len(v) for v in confirmed.values())
    if not total:
        print("Nothing to remove.")
        return
    print("\nTop sender domains in this removal:")
    for dname, n in sorted(dom_count.items(), key=lambda kv: -kv[1])[:15]:
        print(f"  {n:6}  {dname}")
    phrase = f"DELETE JUNK {total}"
    print(f"\n!! This PERMANENTLY removes {total} messages from COMCAST. They are NOT archived in Gmail or anywhere else.")
    ans = input(f"Type exactly '{phrase}' to continue, anything else cancels: ")
    if ans.strip() != phrase:
        print("Cancelled. Nothing was removed.")
        return
    removed = 0
    for f, uids in confirmed.items():
        if not uids:
            continue
        typ, _ = cc.select(q(f))  # read-write
        if typ != "OK":
            print(f"  skip (cannot open read-write): {f}"); continue
        for i in range(0, len(uids), 200):
            cc.uid("STORE", ",".join(uids[i:i + 200]), "+FLAGS.SILENT", "(\\Deleted)")
        cc.expunge()
        removed += len(uids)
        print(f"  {f}: removed {len(uids)}")
    print(f"\nDone. Removed {removed} junk messages from Comcast.")


if __name__ == "__main__":
    main()
