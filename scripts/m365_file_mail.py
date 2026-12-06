#!/usr/bin/env python3
"""
m365_file_mail.py - files Microsoft 365 Inbox mail into your folder tree by sender, using Microsoft Graph.
The M365 counterpart of gmail_file_mail.py. Outlook mail lives in ONE folder, so filing = MOVING a message.
Dry run by default (changes nothing). It never deletes. Flagged mail and the last N days (default 7) stay in the Inbox.

Sign-in: YOU sign in. It prints a code and a Microsoft web address; open it, enter the code, sign in as
<work address> and approve "Read and write your mail". It never sees your password.

HOW IT DECIDES (first match wins)
  1. DMARC / aggregate-report subjects ............................ -> 9-Archive & System/3-Newsletters & Notifications/Reports
  2. YOUR decisions (m365_needs_decision.csv rows with a 'folder')  -> that folder   (override everything below)
  3. Tier A: senders you already filed in a folder (>= 90% of >= 3 messages, or a whole consistent domain)
  4. Tier B: heuristics - newsletters / promos / job alerts -> Newsletters; notifications / vendors -> Tools & Vendors;
             receipts, invoices, statements -> 4-Hartzman Partners LLC/4-Finance & Invoices
  5. Everyone else (real contacts, clients) -> stays in the Inbox until you decide (m365_needs_decision.csv, biggest first)
Folders must already exist (nothing is created); a rule pointing at a missing folder is reported and skipped.

RUNS
  1) python m365_file_mail.py --out {M365_FILING}
       reads the folder tree, learns rules, scans the Inbox (about 5-10 min), writes: m365_filing_rules.txt,
       m365_needs_decision.csv (domains, biggest first: fill in the 'folder' column), coverage_report.txt, m365_filing_plan.csv
  2) python m365_file_mail.py --out {M365_FILING} --use-cache --decisions {M365_FILING}\\m365_needs_decision.csv
       (seconds; re-plan after you fill in decisions. Still a dry run.)
  3) same command plus --apply   (type FILE <count>; moves in batches of 20; logs to m365_filed_log.csv)
Options: --keep-recent-days 7  --gmail-hints {GMAIL_FILING}\\decisions_combined.csv (suggests folders from your Gmail decisions)
         --min-count 3  --purity 0.9  --target 0.95
"""
import argparse
import csv
import os
import pickle
import re
import sys
import time
import urllib.parse
from collections import Counter, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from cleanup_paths import addr
import m365_inbox_sweep as ms     # http(), sign_in(), GRAPH
import build_label_rules as bl    # learn(), heuristic(), RECEIPT_SUBJ, PUBLIC, ME

GRAPH = ms.GRAPH
NOTIF = "9-Archive & System/3-Newsletters & Notifications"
F_NEWS = NOTIF + "/Newsletters"
F_TOOLS = NOTIF + "/Tools & Vendors"
F_REPORTS = NOTIF + "/Reports"
F_FIN = "4-Hartzman Partners LLC/4-Finance & Invoices"
# Gmail label (heuristic or your Gmail decision) -> M365 folder. Edit freely.
LABEL_TO_FOLDER = {
    bl.L_JOBS: F_NEWS, bl.L_NEWS: F_NEWS, bl.L_PROMO: F_NEWS,
    bl.L_NOTIF: F_TOOLS, bl.L_RECEIPT: F_FIN,
}
SYSTEM_FOLDERS = {"inbox", "sent items", "drafts", "deleted items", "junk email", "outbox", "archive", "conversation history",
                  "rss feeds", "notes", "clutter", "sync issues", "scheduled", "calendar", "contacts", "journal", "tasks",
                  "conversation action settings", "quick step settings", "suggested contacts", "yammer root", "social activity notifications"}
DMARC = re.compile(r"\bDMARC\b|Report Domain|aggregate report|Submitter:|rua report", re.I)
ME = set(bl.ME) | {addr('work')}


# ---------------------------------------------------------------- folder tree
def get_tree(token):
    """Return ({path: id}, {path: totalItemCount}) for every mail folder below the mailbox root."""
    paths, counts = {}, {}

    def walk(url, prefix):
        while url:
            d = ms.http("GET", url, token)
            for f in d.get("value", []):
                p = (prefix + "/" if prefix else "") + f["displayName"]
                paths[p] = f["id"]
                counts[p] = f.get("totalItemCount", 0)
                if f.get("childFolderCount", 0):
                    walk(f"{GRAPH}/me/mailFolders/{f['id']}/childFolders?$top=100&$select=id,displayName,childFolderCount,totalItemCount", p)
            url = d.get("@odata.nextLink")

    walk(f"{GRAPH}/me/mailFolders?$top=100&$select=id,displayName,childFolderCount,totalItemCount", "")
    return paths, counts


def addr_of(m, key="from"):
    return ((m.get(key) or {}).get("emailAddress", {}).get("address") or "").lower().strip()


def scan_folder_senders(token, folder_id):
    out, url = [], f"{GRAPH}/me/mailFolders/{folder_id}/messages?$select=from&$top=100"
    while url:
        d = ms.http("GET", url, token)
        out += [addr_of(m) for m in d.get("value", []) if addr_of(m)]
        url = d.get("@odata.nextLink")
    return out


def scan_sent(token):
    out, url = set(), f"{GRAPH}/me/mailFolders/sentitems/messages?$select=toRecipients,ccRecipients&$top=100"
    while url:
        d = ms.http("GET", url, token)
        for m in d.get("value", []):
            for r in (m.get("toRecipients") or []) + (m.get("ccRecipients") or []):
                a = (r.get("emailAddress", {}).get("address") or "").lower()
                if a:
                    out.add(a)
        url = d.get("@odata.nextLink")
    return out


def scan_inbox(token):
    """Inbox messages: id, sender, subject, received, flagged, bulk (List-Unsubscribe/Precedence)."""
    sel = "id,subject,from,receivedDateTime,flag,internetMessageHeaders"
    url = f"{GRAPH}/me/mailFolders/inbox/messages?$select={sel}&$top=100&$orderby=receivedDateTime%20desc"
    recs, n_hdr = [], 0
    while url:
        d = ms.http("GET", url, token)
        for m in d.get("value", []):
            hdrs = {h["name"].lower(): h["value"] for h in (m.get("internetMessageHeaders") or [])}
            n_hdr += 1 if hdrs else 0
            bulk = bool(hdrs.get("list-unsubscribe")) or hdrs.get("precedence", "").strip().lower() in ("bulk", "list", "junk")
            recs.append({"id": m["id"], "addr": addr_of(m), "subj": (m.get("subject") or "")[:150],
                         "received": m.get("receivedDateTime", ""), "flagged": (m.get("flag") or {}).get("flagStatus", "notFlagged") != "notFlagged",
                         "bulk": bulk})
        url = d.get("@odata.nextLink")
        if len(recs) % 1000 < 100:
            print(f"  scanned {len(recs)} ...", flush=True)
    if recs and not n_hdr:
        print("  NOTE: Graph returned no message headers, so bulk-mail detection is off; sender patterns are used instead.")
    return recs


# ---------------------------------------------------------------- rules
def resolve(addr, a_rules, d_rules):
    if addr in a_rules:
        return a_rules[addr]
    parts = addr.split("@")[-1].split(".")
    for i in range(len(parts) - 1):
        k = ".".join(parts[i:])
        if k in d_rules:
            return d_rules[k]
    return None


def load_decisions(path):
    """Your rows: 'folder' column (or 'label'). Returns (addr_over, dom_over)."""
    a, d = {}, {}
    if not path or not os.path.exists(path):
        return a, d
    with open(path, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            folder = (r.get("folder") or "").strip()
            key = (r.get("domain_or_address") or "").strip().lower()
            if folder and key and not key.startswith("(no address"):
                (a if "@" in key else d)[key] = folder
    return a, d


def load_hints(path):
    """Gmail decisions -> {domain_or_address: gmail label}, used only to suggest folders."""
    out = {}
    if not path or not os.path.exists(path):
        return out
    with open(path, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            if (r.get("label") or "").strip():
                out[(r.get("domain_or_address") or "").strip().lower()] = r["label"].strip()
    return out


def main():
    ap = argparse.ArgumentParser(description="File M365 Inbox mail into folders by sender (Graph). Dry run by default.")
    ap.add_argument("--out", required=True)
    ap.add_argument("--decisions", help="m365_needs_decision.csv with your 'folder' choices")
    ap.add_argument("--gmail-hints", help="Gmail decisions_combined.csv, used to suggest folders")
    ap.add_argument("--keep-recent-days", type=int, default=7)
    ap.add_argument("--min-count", type=int, default=3)
    ap.add_argument("--purity", type=float, default=0.9)
    ap.add_argument("--target", type=float, default=0.95)
    ap.add_argument("--use-cache", action="store_true")
    ap.add_argument("--create-missing", action="store_true",
                    help="folders named in your decisions that do not exist yet are CREATED when you --apply (never deletes)")
    ap.add_argument("--apply", action="store_true")
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    cache_path = os.path.join(a.out, "m365_scan_cache.pkl")

    if a.apply:
        return apply_plan(a)

    cache = None
    if a.use_cache and os.path.exists(cache_path):
        with open(cache_path, "rb") as f:
            cache = pickle.load(f)
        paths, counts = cache["paths"], cache["counts"]
        print(f"Using the cached scan ({len(cache['inbox'])} Inbox messages, {len(paths)} folders); no sign-in needed.")
    if cache is None:
        token = ms.sign_in()
        ms.announce(token)
        paths, counts = get_tree(token)
        print(f"{len(paths)} mail folders found.")
        label_senders = {}
        for p, fid in sorted(paths.items()):
            top = p.split("/")[0].lower()
            if p.lower() in SYSTEM_FOLDERS or top in SYSTEM_FOLDERS or counts.get(p, 0) == 0:
                continue
            if not re.match(r"^[0-9]-", p) or p.startswith("9-Archive & System/5-Legacy"):
                continue    # only learn from your numbered category folders (not "Old inbox", "Old Sent" or legacy archives)
            label_senders[p] = scan_folder_senders(token, fid)
            print(f"  learned from {p}: {len(label_senders[p])} messages", flush=True)
        replied = scan_sent(token)
        print(f"{len(replied)} addresses you have written to.")
        print("Scanning the Inbox (headers) ...", flush=True)
        inbox = scan_inbox(token)
        cache = {"label_senders": label_senders, "replied": replied, "inbox": inbox, "paths": paths, "counts": counts}
        with open(cache_path, "wb") as f:
            pickle.dump(cache, f)
        print(f"Scan saved to {cache_path}: re-run with --use-cache to re-plan in seconds.")
    label_senders, replied, inbox = cache["label_senders"], cache["replied"], cache["inbox"]

    # --- stats per sender over the Inbox
    stats = defaultdict(lambda: {"n": 0, "unfiled": 0, "inbox_unfiled": 0, "bulk": 0, "receipt": 0, "subj": []})
    for m in inbox:
        if not m["addr"] or m["addr"] in ME:
            continue
        s = stats[m["addr"]]
        s["n"] += 1
        s["unfiled"] += 1
        s["inbox_unfiled"] += 1
        s["bulk"] += 1 if m["bulk"] else 0
        s["receipt"] += 1 if bl.RECEIPT_SUBJ.search(m["subj"]) else 0
        if len(s["subj"]) < 2:
            s["subj"].append(m["subj"][:80])

    # --- tier A (learned from existing folders) and B (heuristics mapped to your folders)
    addr_rules, dom_rules = bl.learn(label_senders, a.min_count, a.purity, 5)
    rules_a = {k: v[0] for k, v in addr_rules.items()}
    rules_d = {k: v[0] for k, v in dom_rules.items()}
    tier = {k: "A" for k in list(rules_a) + list(rules_d)}
    tierC = []
    for ad, s in stats.items():
        if resolve(ad, rules_a, rules_d):
            continue
        h = bl.heuristic(ad, s, replied)
        folder = LABEL_TO_FOLDER.get(h[0]) if h else None
        if folder:
            rules_a[ad] = folder
            tier[ad] = "B"
        else:
            tierC.append((ad, s))

    # --- your decisions override everything
    over_a, over_d = load_decisions(a.decisions)
    missing = set()
    for v in list(rules_a.values()) + list(rules_d.values()) + list(over_a.values()) + list(over_d.values()):
        if v not in paths:
            missing.add(v)
    to_create = set()
    if a.create_missing:
        to_create, missing = missing, set()
        for v in sorted(to_create):
            print(f"  NEW folder (will be created at --apply): {v}")
    for v in sorted(missing):
        print(f"  WARNING: folder '{v}' does not exist in this mailbox; rules to it are skipped. (Use --create-missing to create it.)")

    # --- plan
    cutoff = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime(time.time() - a.keep_recent_days * 86400))
    plan, per, stats_c = [], Counter(), Counter()
    moved_ids = set()
    log_path = os.path.join(a.out, "m365_filed_log.csv")
    if os.path.exists(log_path):
        with open(log_path, encoding="utf-8-sig", newline="") as lf:
            moved_ids = {r[1] for r in csv.reader(lf) if len(r) > 1}
        print(f"{len(moved_ids)} messages are already in the move log and are skipped (the saved scan still lists them).")
    for m in inbox:
        if m["id"] in moved_ids:
            stats_c["already moved earlier"] += 1
            continue
        stats_c["inbox"] += 1
        if not m["addr"] or m["addr"] in ME:
            stats_c["from you"] += 1
            continue
        if m["flagged"]:
            stats_c["flagged (kept)"] += 1
            continue
        if m["received"] >= cutoff:
            stats_c["recent (kept in Inbox)"] += 1
            continue
        folder = F_REPORTS if DMARC.search(m["subj"]) else (resolve(m["addr"], over_a, over_d) or resolve(m["addr"], rules_a, rules_d))
        if not folder or (folder not in paths and folder not in to_create) or folder in missing:
            stats_c["no rule"] += 1
            continue
        plan.append((m["id"], m["addr"], folder, m["subj"], m["received"][:10]))
        per[folder] += 1

    P = lambda n: os.path.join(a.out, n)
    # rules, decisions, plan files
    with open(P("m365_filing_rules.txt"), "w", encoding="utf-8") as f:
        f.write("# M365 filing rules.  from:<address or domain> => <folder>    # tier\n")
        for k, v in sorted({**{x: y for x, y in rules_d.items()}, **rules_a}.items(), key=lambda kv: (kv[1], kv[0])):
            f.write(f"from:{k} => {v}    # {tier.get(k, 'A')}\n")
    hints = load_hints(a.gmail_hints)
    by_dom = defaultdict(lambda: [0, 0, [], []])
    for ad, s in tierC:
        d = ad.split("@")[-1] if ad.split("@")[-1] not in bl.PUBLIC else ad
        x = by_dom[d]
        x[0] += s["unfiled"]
        x[1] += 1
        if len(x[2]) < 3:
            x[2].append(ad.split("@")[0])
        if len(x[3]) < 2:
            x[3] += s["subj"][:1]
    rows = sorted(by_dom.items(), key=lambda kv: -kv[1][0])
    covered_ab = sum(s["unfiled"] for ad, s in stats.items() if (resolve(ad, rules_a, rules_d)))
    total_unf = sum(s["unfiled"] for s in stats.values()) or 1
    nd_path = P("m365_needs_decision.csv")
    if os.path.exists(nd_path):
        # never overwrite the file you edit: write the regenerated list beside it
        nd_path = P("m365_needs_decision_regenerated.csv")
        print(f"(m365_needs_decision.csv already exists and is left untouched; fresh list written to {os.path.basename(nd_path)})")
    with open(nd_path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["domain_or_address", "messages", "senders", "folder", "gmail_hint", "example_senders", "sample_subjects"])
        cum = covered_ab
        for d, (n, ns, ex_, sj) in rows:
            hint = hints.get(d, "")
            sugg = LABEL_TO_FOLDER.get(hint, "")
            w.writerow([d, n, ns, sugg, hint, ", ".join(ex_), " | ".join(sj)])
    with open(P("m365_filing_plan.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["id", "from", "folder", "subject", "received"])
        w.writerows(plan)
    with open(P("m365_filing_summary.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["folder", "messages"])
        w.writerows(per.most_common())

    n = len(plan)
    lines = [f"Inbox: {stats_c['inbox']} messages; from you: {stats_c['from you']}; flagged (kept): {stats_c['flagged (kept)']}; "
             f"last {a.keep_recent_days} days (kept): {stats_c['recent (kept in Inbox)']}.",
             f"A rule would move {n} messages now; {stats_c['no rule']} older messages have no rule yet.",
             f"Senders by tier: A (learned) {sum(1 for k in tier if tier[k] == 'A')}, B (heuristic) {sum(1 for k in tier if tier[k] == 'B')}, "
             f"C (needs you) {len(tierC)} senders in {len(rows)} domains -> m365_needs_decision.csv"]
    print("\n" + "\n".join(lines))
    for folder, c in per.most_common():
        print(f"  {c:6}  {folder}")
    with open(P("coverage_report.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    print(f"\nPlan: {P('m365_filing_plan.csv')}. NOTHING WAS CHANGED. Fill in 'folder' in m365_needs_decision.csv, "
          "re-run with --use-cache --decisions <that file>, then add --apply.")


def ensure_folder(token, paths, path):
    """Create a mail folder (and any missing parents) at the mailbox top level or under its parent. Additive only."""
    if path in paths:
        return paths[path]
    if "/" in path:
        parent, name = path.rsplit("/", 1)
        pid = ensure_folder(token, paths, parent)
        url = f"{GRAPH}/me/mailFolders/{pid}/childFolders"
    else:
        name, url = path, f"{GRAPH}/me/mailFolders"
    d = ms.http("POST", url, token, data={"displayName": name})
    paths[path] = d["id"]
    return d["id"]


def apply_plan(a):
    path = os.path.join(a.out, "m365_filing_plan.csv")
    if not os.path.exists(path):
        sys.exit("No m365_filing_plan.csv. Run the dry run first.")
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    token = ms.sign_in()
    ms.announce(token)
    paths, _ = get_tree(token)
    by_folder = defaultdict(list)
    new_folders = set()
    for r in rows:
        if r["folder"] in paths:
            by_folder[r["folder"]].append(r)
        elif a.create_missing:
            by_folder[r["folder"]].append(r)
            new_folders.add(r["folder"])
        else:
            print(f"  skipping {r['from']}: folder '{r['folder']}' not found (use --create-missing to create it)")
    total = sum(len(v) for v in by_folder.values())
    print(f"\n{total} messages will be MOVED (not deleted) into {len(by_folder)} folders.")
    for fo, v in sorted(by_folder.items(), key=lambda kv: -len(kv[1])):
        print(f"  {len(v):6}  {fo}" + ("   [NEW folder, will be created]" if fo in new_folders else ""))
    phrase = f"FILE {total}"
    if not total or input(f"\nType exactly '{phrase}' to continue, anything else cancels: ").strip() != phrase:
        print("Cancelled. Nothing was moved.")
        return
    for fo in sorted(new_folders, key=lambda s: (s.count("/"), s)):
        ensure_folder(token, paths, fo)
        print(f"  created folder {fo}")
    log = os.path.join(a.out, "m365_filed_log.csv")
    done = failed = 0
    with open(log, "a", newline="", encoding="utf-8-sig") as lf:
        lw = csv.writer(lf)
        for fo, v in sorted(by_folder.items(), key=lambda kv: -len(kv[1])):
            dest = paths[fo]
            for i in range(0, len(v), 20):
                chunk = v[i:i + 20]
                reqs = [{"id": str(k), "method": "POST", "url": f"/me/messages/{m['id']}/move",
                         "headers": {"Content-Type": "application/json"}, "body": {"destinationId": dest}}
                        for k, m in enumerate(chunk)]
                for attempt in range(3):
                    res = ms.http("POST", GRAPH + "/$batch", token, data={"requests": reqs})
                    retry = [r for r in res.get("responses", []) if r.get("status") in (429, 503, 504)]
                    ok = [r for r in res.get("responses", []) if 200 <= r.get("status", 0) < 300]
                    for r in ok:
                        m = chunk[int(r["id"])]
                        lw.writerow([time.strftime("%Y-%m-%dT%H:%M:%S"), m["id"], m["from"], fo])
                    done += len(ok)
                    left = [int(r["id"]) for r in retry]
                    failed_now = len(res.get("responses", [])) - len(ok) - len(retry)
                    failed += failed_now
                    if not left:
                        break
                    time.sleep(5 + attempt * 5)
                    reqs = [q for q in reqs if int(q["id"]) in left]
                else:
                    failed += len(left)
            print(f"  {fo}: {len(v)} processed ({done}/{total}, failed {failed})", flush=True)
            lf.flush()
    print(f"\nMoved {done} messages. Failed: {failed}. Nothing was deleted. Log: {log}")


if __name__ == "__main__":
    main()
