#!/usr/bin/env python3
"""
sweep_folders.py - ONE-OFF clean-up beyond the Inbox: files Sent / Old / Archive folders by your rules and clears Junk.
Dry run by default; --apply does it. Nothing is permanently deleted: mail is MOVED (to a folder, or to Deleted Items / Trash for junk).
Never touches flagged (Gmail: starred) mail or anything newer than --days (default 3). Uses the credentials stored by nightly_setup.py.

  M365    Inbox, Old inbox, Archive : by SENDER rule -> folder (DMARC reports -> Reports); no rule: Inbox/Old inbox -> Archive, Archive stays
          Sent Items, Old Sent      : by RECIPIENT rule -> folder; no rule: Old Sent -> Sent Items, Sent Items stays
          Junk Email                : everything -> Deleted Items (recoverable)
          Then Old inbox / Old Sent (and empty Deleted Items sub-folders) are deleted IF they are empty.
  Comcast INBOX                     : sender rule -> folder, else "Inbox Archive"
          Sent, Archive             : rule -> folder, else stays
          Junk                      : everything -> Trash
  Gmail   Sent Mail                 : adds the recipient-rule label to unlabelled sent mail (stays in Sent). Spam is checked separately.
Log of every move: {NIGHTLY}\\sweep\\sweep_<time>.csv
  python sweep_folders.py [--apply] [--only m365,comcast,gmail] [--days 3] [--max 20000]
"""
import os as _cp_os
import sys as _cp_sys
_cp_sys.path.insert(0, _cp_os.path.dirname(_cp_os.path.abspath(__file__)))
from cleanup_paths import COMCAST_FILING, M365_FILING, NIGHTLY
import argparse
import csv
import datetime as dt
import os
import re
import sys
import time
from collections import Counter, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nightly_setup as ns
import nightly_inbox_cleanup as nc

OUT = rf"{NIGHTLY}\sweep"
os.makedirs(OUT, exist_ok=True)
LOG = os.path.join(OUT, f"sweep_{time.strftime('%Y%m%d_%H%M%S')}.csv")
_logf = open(LOG, "w", newline="", encoding="utf-8-sig")
_log = csv.writer(_logf)
_log.writerow(["account", "from_folder", "to", "id", "who", "subject"])


def logrow(*r):
    _log.writerow(r)
    _logf.flush()


# ------------------------------------------------------------------------------------------------- M365
def m365(a, sec):
    import m365_inbox_sweep as ms
    import m365_file_mail as mf
    token = ns.m365_refresh(sec)
    if not token:
        print("M365: stored sign-in expired; run nightly_setup.py")
        return
    G = ms.GRAPH
    paths, _ = mf.get_tree(token)
    rules, over = nc.read_rule_file(nc.M365_RULES), nc.read_decision_file(nc.M365_DECISIONS, "folder")
    # find top-level folders by name
    top = {}
    url = f"{G}/me/mailFolders?$top=100"
    while url:
        d = ms.http("GET", url, token)
        for f in d.get("value", []):
            top[f["displayName"].lower()] = f
        url = d.get("@odata.nextLink")
    cutoff = (dt.datetime.now(dt.timezone.utc) - dt.timedelta(days=a.days)).strftime("%Y-%m-%dT%H:%M:%SZ")

    def listing(fid, old_only=True):
        q = f"{G}/me/mailFolders/{fid}/messages?$top=100&$select=id,subject,from,toRecipients,receivedDateTime,flag"
        if old_only:
            q += "&$filter=" + urllib_quote(f"receivedDateTime lt {cutoff}")
        out = []
        url = q
        while url:
            d = ms.http("GET", url, token)
            out += d.get("value", [])
            url = d.get("@odata.nextLink")
        return out

    def flagged(m):
        return (m.get("flag") or {}).get("flagStatus") == "flagged"

    def to_addrs(m):
        return [((r.get("emailAddress") or {}).get("address") or "").lower() for r in (m.get("toRecipients") or [])]

    def frm(m):
        return ((m.get("from") or {}).get("emailAddress", {}).get("address") or "").lower()

    trash = nc.load_trash(str(M365_FILING / "trash_domains.txt"))
    sections = [  # (display name, kind, fallback)  kind: in/sent
        ("inbox", "in", "archive"), ("old inbox", "in", "archive"), ("archive", "in", None),
        ("sent items", "sent", None), ("old sent", "sent", "sentitems"),
    ]
    plan = []     # (msg_id, dest_id, label, from_folder, who, subject)
    kept = Counter()
    for name, kind, fallback in sections:
        f = top.get(name)
        if not f:
            print(f"M365 {name}: folder not found, skipped")
            continue
        msgs = listing(f["id"], old_only=(name not in ("old inbox", "old sent")))
        n_flag = n_stay = 0
        dest = Counter()
        for m in msgs:
            if flagged(m):
                n_flag += 1
                continue
            if kind == "in":
                who = frm(m)
                folder = mf.F_REPORTS if mf.DMARC.search(m.get("subject") or "") else nc.pick(who, over, rules)
            else:
                who = ""
                folder = None
                for ad in to_addrs(m):
                    folder = nc.pick(ad, over, rules)
                    if folder:
                        who = ad
                        break
                who = who or (to_addrs(m) or [""])[0]
            if kind == "in" and nc.is_trash(who, trash):
                did, label = "deleteditems", "Deleted Items (spam list)"
            elif folder and folder in paths:
                did, label = paths[folder], folder
            elif fallback:
                did, label = fallback, ("Archive" if fallback == "archive" else "Sent Items")
            else:
                n_stay += 1
                continue
            if (f["id"] == did) or (name == "archive" and label == "Archive"):
                n_stay += 1
                continue
            plan.append((m["id"], did, label, name, who, m.get("subject") or ""))
            dest[label] += 1
        print(f"\nM365 {name}: {len(msgs)} candidates ({'all ages' if name in ('old inbox','old sent') else f'older than {a.days} days'}); "
              f"{n_flag} flagged kept, {n_stay} no rule/stay, {sum(dest.values())} to move")
        for lab, n in dest.most_common(10):
            print(f"   move {n:4} -> {lab}")
        kept[name] = (n_flag, n_stay)
    # junk
    jf = top.get("junk email")
    junk = listing(jf["id"], old_only=False) if jf else []
    print(f"\nM365 Junk Email: {len(junk)} messages -> Deleted Items")
    for m in junk:
        plan.append((m["id"], "deleteditems", "Deleted Items (junk)", "junk email", frm(m), m.get("subject") or ""))
    if len(plan) > a.max:
        print(f"M365 STOPPED: {len(plan)} moves exceeds --max {a.max}")
        return
    if not a.apply:
        print(f"\nM365 dry run: {len(plan)} moves planned.")
        return
    done = failed = 0
    for i in range(0, len(plan), 20):
        chunk = plan[i:i + 20]
        reqs = [{"id": str(k), "method": "POST", "url": f"/me/messages/{p[0]}/move",
                 "headers": {"Content-Type": "application/json"}, "body": {"destinationId": p[1]}} for k, p in enumerate(chunk)]
        res = ms.http("POST", G + "/$batch", token, data={"requests": reqs})
        for r in res.get("responses", []):
            p = chunk[int(r["id"])]
            if 200 <= r.get("status", 0) < 300:
                done += 1
                logrow("m365", p[3], p[2], p[0], p[4], p[5])
            else:
                failed += 1
        if (i // 20) % 25 == 0:
            print(f"   ... {done} moved", flush=True)
    print(f"M365 moved {done}, failed {failed}")
    # delete emptied folders (only if truly empty)
    for nm in ("old inbox", "old sent"):
        f = top.get(nm)
        if not f:
            continue
        cur = ms.http("GET", f"{G}/me/mailFolders/{f['id']}?$select=totalItemCount,childFolderCount", token)
        if cur.get("totalItemCount", 1) == 0 and cur.get("childFolderCount", 1) == 0:
            ms.http("DELETE", f"{G}/me/mailFolders/{f['id']}", token)
            print(f"   deleted empty folder: {f['displayName']} (it now sits in Deleted Items)")
        else:
            print(f"   NOT deleted: {f['displayName']} still has {cur.get('totalItemCount')} item(s)")
    di = top.get("deleted items")
    if di:
        d = ms.http("GET", f"{G}/me/mailFolders/{di['id']}/childFolders?$top=50&$select=id,displayName,totalItemCount,childFolderCount", token)
        for c in d.get("value", []):
            if c["displayName"].lower() in ("old email", "old sent") and c["totalItemCount"] == 0 and c["childFolderCount"] == 0:
                ms.http("DELETE", f"{G}/me/mailFolders/{c['id']}", token)
                print(f"   deleted empty folder: Deleted Items/{c['displayName']}")


def urllib_quote(s):
    import urllib.parse
    return urllib.parse.quote(s, safe="=:$,'")


# ------------------------------------------------------------------------------------------------- Comcast
def comcast(a, sec):
    import archive_comcast_to_gmail as ac
    import build_xfinity_rules as bx
    os.environ["COMCAST_PW"] = sec["comcast"]
    imap = ac.connect(ac.COMCAST_HOST, nc.COMCAST_USER, "Comcast", False)
    rules = {k: bx.map_label(v) for k, v in nc.read_rule_file(nc.COMCAST_RULES).items()}
    over = {k: bx.map_label(v) for k, v in nc.read_decision_file(nc.COMCAST_DECISIONS, "label").items()}
    rules = {k: v for k, v in rules.items() if v}
    over = {k: v for k, v in over.items() if v}
    server = {s if isinstance(s, str) else s[0] for s in ac.list_folders(imap)}
    trash = nc.load_trash(str(COMCAST_FILING / "trash_domains.txt"))
    replied = None
    if any(k in __import__("build_label_rules").PUBLIC for k in trash):
        import export_gmail_old_mail as ex, build_label_rules as bl
        os.environ["GMAIL_PW"] = sec["gmail"]
        replied = bl.scan_sent(ex.connect(nc.GMAIL_USER, False))
    before = (dt.datetime.now() - dt.timedelta(days=a.days)).strftime("%d-%b-%Y")
    plan = {}      # (src, dest) -> [uids]
    srcs = [(x, "in", None, True) for x in a.comcast_src.split("|")] if a.comcast_src else         [("INBOX", "in", nc.COMCAST_DEST, True), ("Sent", "sent", None, True), ("Archive", "in", None, True)]
    for src, kind, fallback, old_only in srcs:
        imap = ac.live(imap)
        imap.select(ac.q(src), readonly=True)
        typ, d = imap.uid("SEARCH", None, "UNFLAGGED", "BEFORE", before)
        uids = d[0].split() if typ == "OK" and d and d[0] else []
        typ, d = imap.uid("SEARCH", None, "FLAGGED")
        nfl = len(d[0].split()) if typ == "OK" and d and d[0] else 0
        field = "FROM" if kind == "in" else "TO"
        dest, stay = Counter(), 0
        for i in range(0, len(uids), 200):
            chunk = b",".join(uids[i:i + 200]).decode()
            typ, data = imap.uid("FETCH", chunk, f"(BODY.PEEK[HEADER.FIELDS ({field})])")
            got = {}
            for part in data or []:
                if isinstance(part, tuple):
                    m = re.search(rb"UID (\d+)", part[0])
                    if m:
                        txt = part[1].decode("utf-8", "replace").split(":", 1)[-1]
                        got[m.group(1).decode()] = [nc.addr_of(x) for x in re.split(r",\s*(?=[^,]*<|[^,]*@)", txt.replace("\r\n ", " "))]
            for u in uids[i:i + 200]:
                addrs = got.get(u.decode(), [])
                f = None
                if kind == "in" and addrs and nc.is_trash(addrs[0], trash, replied):
                    plan.setdefault((src, "Trash"), []).append(u)
                    dest["Trash (spam list)"] += 1
                    continue
                for ad in addrs:
                    if bx.SECURITY.search(ad):
                        continue
                    f = nc.pick(ad, over, rules)
                    if f and bx.FIN.search(ad):
                        f = bx.FINANCE
                    if f:
                        break
                if not f or (server and f not in server):
                    f = fallback
                if not f or f == src or (src == "INBOX" and f == "INBOX"):
                    stay += 1
                    continue
                plan.setdefault((src, f), []).append(u)
                dest[f] += 1
        print(f"\nComcast {src}: {len(uids)} unflagged older than {a.days} days ({nfl} flagged kept); {stay} no rule/stay; {sum(dest.values())} to move")
        for f, n in dest.most_common(10):
            print(f"   move {n:4} -> {f}")
    # junk
    imap = ac.live(imap)
    typ, _ = imap.select("Junk", readonly=True)
    typ, d = imap.uid("SEARCH", None, "ALL")
    junk = [] if a.comcast_src else (d[0].split() if typ == "OK" and d and d[0] else [])
    print(f"\nComcast Junk: {len(junk)} messages -> Trash")
    if junk:
        plan[("Junk", "Trash")] = junk
    total = sum(len(v) for v in plan.values())
    if total > a.max:
        print(f"Comcast STOPPED: {total} moves exceeds --max {a.max}")
        return
    if not a.apply:
        print(f"\nComcast dry run: {total} moves planned.")
        return
    done = 0
    for (src, f), ul in plan.items():
        for i in range(0, len(ul), 200):
            chunk = b",".join(ul[i:i + 200]).decode()
            imap = ac.live(imap)
            imap.create(ac.q(f))
            imap.select(ac.q(src))
            typ, _ = imap.uid("COPY", chunk, ac.q(f))
            if typ != "OK":
                print(f"Comcast FAILED copying {src} -> {f}; nothing removed from those. Stopping.")
                return
            imap.uid("STORE", chunk, "+FLAGS.SILENT", "(\\Deleted)")
            imap.expunge()
            done += len(ul[i:i + 200])
            logrow("comcast", src, f, f"{len(ul[i:i+200])} uids", "", "")
        print(f"   {src} -> {f}: {len(ul)} moved", flush=True)
    print(f"Comcast moved {done}")


# ------------------------------------------------------------------------------------------------- Gmail
def gmail(a, sec):
    import export_gmail_old_mail as ex
    import build_label_rules as bl
    import gmail_file_mail as gf
    import gmail_label_fix as gx
    os.environ["GMAIL_PW"] = sec["gmail"]
    gm = ex.connect(nc.GMAIL_USER, False)
    sel = '"' + ex.ALL_MAIL + '"'
    existing = gf.existing_labels(gm)
    rules, over = nc.read_rule_file(nc.GMAIL_RULES), nc.read_decision_file(nc.GMAIL_DECISIONS, "label")
    ok = {}

    def target(addr):
        t = nc.pick(addr, over, rules)
        if not t or t.strip().upper() in ("DELETE", "TRASH", "SKIP", "IGNORE"):
            return None
        if t not in ok:
            if t not in existing and (t + "/General") in existing and gf.label_leaf_problem(t, existing):
                t = t + "/General"
            ok[t] = (t in existing) and not gf.label_leaf_problem(t, existing)
        return t if ok.get(t) else None

    gm.select(sel, readonly=True)
    typ, data = gm.uid("SEARCH", None, "X-GM-RAW", f'"in:sent -is:starred older_than:{a.days}d"')
    uids = data[0].split() if typ == "OK" and data and data[0] else []
    print(f"\nGmail Sent Mail: {len(uids)} unstarred messages older than {a.days} days")
    add, labelled, norule = {}, 0, 0
    for blob, hdr in bl.iter_fetch(gm, sel, uids, "(UID X-GM-LABELS BODY.PEEK[HEADER.FIELDS (TO)])"):
        if blob is None:
            continue
        uid = re.search(rb"UID (\d+)", blob).group(1).decode()
        labels = [bl.prettify(x) for x in ex.parse_labels(blob)]
        if any(not bl.is_skipped_label(x) for x in labels):
            labelled += 1
            continue
        txt = bl.email.message_from_bytes(hdr).get("To") or ""
        t = None
        for part in re.split(r",\s*(?![^<]*>)", bl.decode_hdr(txt)):
            t = target(nc.addr_of(part))
            if t:
                break
        if t:
            add.setdefault(t, []).append(uid)
        else:
            norule += 1
    n_add = sum(len(v) for v in add.values())
    for t, ul in sorted(add.items(), key=lambda kv: -len(kv[1]))[:10]:
        print(f"   label {len(ul):4} -> {t}")
    print(f"   {labelled} already labelled, {n_add} get a label, {norule} have no rule (stay in Sent Mail, unlabelled)")
    print("Gmail Spam: nothing to delete (in:spam is empty)")
    if not a.apply or not n_add:
        return
    done = 0
    for t, ul in add.items():
        for i in range(0, len(ul), 200):
            gm = ex.live(gm)
            gm.select(sel)
            typ, _ = gm.uid("STORE", ",".join(ul[i:i + 200]), "+X-GM-LABELS", f"({gx.q(t)})")
            if typ != "OK":
                print(f"Gmail FAILED adding labels after {done}")
                return
            done += len(ul[i:i + 200])
    logrow("gmail", "Sent Mail", "labels added", n_add, "", "")
    print(f"Gmail labelled {done} sent messages")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--only", default="m365,comcast,gmail")
    ap.add_argument("--days", type=int, default=3)
    ap.add_argument("--max", type=int, default=20000)
    ap.add_argument("--comcast-src", default="", help="only these Comcast folders, e.g. 'Inbox Archive' (| separated)")
    a = ap.parse_args()
    sec = ns.load_secrets()
    print(f"===== {time.strftime('%Y-%m-%d %H:%M:%S')} sweep_folders ({'APPLY' if a.apply else 'DRY RUN'}) =====")
    for name, fn in (("m365", m365), ("comcast", comcast), ("gmail", gmail)):
        if name in a.only.split(","):
            try:
                fn(a, sec)
            except Exception as e:
                print(f"{name} FAILED: {type(e).__name__}: {e}")
    print(f"\nLog: {LOG}")


if __name__ == "__main__":
    main()
