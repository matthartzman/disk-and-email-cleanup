#!/usr/bin/env python3
"""
analyze_archives.py - READ-ONLY. Looks at what is sitting in the archive folders (M365 Archive; Comcast Inbox Archive and Archive)
and proposes MORE filing rules so less stays in "archive". Changes nothing.

For every sender in those folders it tries, in order: your existing rules for that mailbox -> your rules from the OTHER two mailboxes
(Gmail / M365 / Comcast, translated to this mailbox's folders) -> the same heuristics the Gmail analysis used (newsletter, bulk,
receipt, job alert) -> otherwise "needs a decision". Output in {NIGHTLY}\\archive_analysis\\ :
  summary.txt, proposed_comcast.csv, proposed_m365.csv  (columns: domain_or_address, messages, proposed_folder, reason, sample_subject)
  needs_decision_comcast.csv / needs_decision_m365.csv   (biggest remaining senders; fill the 'folder' column)
"""
import os as _cp_os
import sys as _cp_sys
_cp_sys.path.insert(0, _cp_os.path.dirname(_cp_os.path.abspath(__file__)))
from cleanup_paths import NIGHTLY
import csv
import email
import email.header
import os
import re
import sys
from collections import Counter, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nightly_setup as ns
import nightly_inbox_cleanup as nc
import build_label_rules as bl

OUT = rf"{NIGHTLY}\archive_analysis"
os.makedirs(OUT, exist_ok=True)
SEC = re.compile(r"account-security|accountprotection|security-noreply|ealerts|alerts@|alerts-|tradealerts|password|verif|signin|sign-in", re.I)


def dh(v):
    try:
        return str(email.header.make_header(email.header.decode_header(v or "")))
    except Exception:
        return v or ""


def new_stat():
    return {"n": 0, "bulk": 0, "receipt": 0, "subj": ""}


def add_stat(stats, addr, subj, bulk):
    s = stats[addr]
    s["n"] += 1
    s["bulk"] += 1 if bulk else 0
    s["receipt"] += 1 if bl.RECEIPT_SUBJ.search(subj or "") else 0
    s["subj"] = s["subj"] or (subj or "")[:80]


def scan_comcast(sec, folders):
    import archive_comcast_to_gmail as ac
    os.environ["COMCAST_PW"] = sec["comcast"]
    imap = ac.connect(ac.COMCAST_HOST, nc.COMCAST_USER, "Comcast", False)
    stats = defaultdict(new_stat)
    for f in folders:
        imap = ac.live(imap)
        typ, _ = imap.select(ac.q(f), readonly=True)
        typ, d = imap.uid("SEARCH", None, "ALL")
        uids = d[0].split() if typ == "OK" and d and d[0] else []
        print(f"Comcast {f}: scanning {len(uids)} messages", flush=True)
        for i in range(0, len(uids), 300):
            chunk = b",".join(uids[i:i + 300]).decode()
            imap = ac.live(imap)
            typ, data = imap.uid("FETCH", chunk, "(BODY.PEEK[HEADER.FIELDS (FROM SUBJECT LIST-UNSUBSCRIBE)])")
            for part in data or []:
                if isinstance(part, tuple):
                    m = email.message_from_bytes(part[1])
                    ad = nc.addr_of(dh(m.get("From")))
                    if ad:
                        add_stat(stats, ad, dh(m.get("Subject")), bool(m.get("List-Unsubscribe")))
    return stats


def scan_m365(sec):
    import m365_inbox_sweep as ms
    import m365_file_mail as mf
    token = ns.m365_refresh(sec)
    G = ms.GRAPH
    stats = defaultdict(new_stat)
    url = f"{G}/me/mailFolders/archive/messages?$top=100&$select=from,subject"
    n = 0
    while url:
        d = ms.http("GET", url, token)
        for m in d.get("value", []):
            ad = ((m.get("from") or {}).get("emailAddress", {}).get("address") or "").lower()
            if ad:
                add_stat(stats, ad, m.get("subject"), False)
                n += 1
        url = d.get("@odata.nextLink")
    print(f"M365 Archive: scanned {n} messages", flush=True)
    paths, _ = mf.get_tree(token)
    return stats, paths


def propose(stats, own, translate, valid, heur_map, replied=None):
    """-> {key: (folder, reason)} per address, plus per-address counts."""
    gm_rules = nc.read_rule_file(nc.GMAIL_RULES)
    gm_over = nc.read_decision_file(nc.GMAIL_DECISIONS, "label")
    m3_rules = nc.read_rule_file(nc.M365_RULES)
    m3_over = nc.read_decision_file(nc.M365_DECISIONS, "folder")
    cc_rules = nc.read_rule_file(nc.COMCAST_RULES)
    res = {}
    for ad, s in stats.items():
        if SEC.search(ad):
            res[ad] = (None, "security/alert sender: leave")
            continue
        got = None
        t = nc.pick(ad, own[1], own[0])
        if t and t in valid:
            got = (t, "existing rule")
        if not got:
            for nm, tb, ov in (("Gmail rules", gm_rules, gm_over), ("M365 rules", m3_rules, m3_over), ("Comcast rules", cc_rules, {})):
                t = translate(nc.pick(ad, ov, tb))
                if t and t in valid:
                    got = (t, f"from your {nm}")
                    break
        if not got:
            h = bl.heuristic(ad, s, set())
            dom = ad.split("@")[-1]
            if not h and replied is not None and ad not in replied and s["n"] >= 3 and dom not in bl.PUBLIC:
                h = (bl.L_RECEIPT, "you never wrote to them, receipt-like subjects") if s["receipt"] / s["n"] >= 0.3 else                     (bl.L_NOTIF, "you never wrote to them (>=3 msgs): automated sender")
            if h:
                t = heur_map(h[0])
                if t and t in valid:
                    got = (t, "heuristic: " + h[1])
        res[ad] = got or (None, "")
    return res


def report(name, stats, res):
    total = sum(s["n"] for s in stats.values())
    by_folder, why = Counter(), Counter()
    prop = defaultdict(lambda: [0, None, None, ""])    # domain-or-addr -> [count, folder, reason, sample]
    left = defaultdict(lambda: [0, ""])
    for ad, s in stats.items():
        folder, reason = res[ad]
        if folder and reason != "existing rule":
            by_folder[folder] += s["n"]
            why[reason.split(":")[0]] += s["n"]
            p = prop[ad]
            p[0] += s["n"]; p[1] = folder; p[2] = reason; p[3] = s["subj"]
        elif not folder and "security" not in reason:
            dom = ad.split("@")[-1]
            left[dom][0] += s["n"]
            left[dom][1] = left[dom][1] or s["subj"]
    with open(os.path.join(OUT, f"proposed_{name}.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["domain_or_address", "messages", "proposed_folder", "reason", "sample_subject"])
        for k, (n, fo, re_, sub) in sorted(prop.items(), key=lambda kv: -kv[1][0]):
            w.writerow([k, n, fo, re_, sub])
    with open(os.path.join(OUT, f"needs_decision_{name}.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["domain_or_address", "messages", "folder", "sample_subject"])
        for k, (n, sub) in sorted(left.items(), key=lambda kv: -kv[1][0]):
            w.writerow([k, n, "", sub])
    new_cov = sum(by_folder.values())
    stay = sum(n for n, _ in left.values())
    lines = [f"\n== {name.upper()} ==  {total} messages scanned",
             f"  would ALSO be covered by an existing rule (already fileable): {sum(s['n'] for a_, s in stats.items() if res[a_][1] == 'existing rule')}",
             f"  NEW proposed rules cover: {new_cov} messages in {len(prop)} senders  ({dict(why)})",
             f"  still needs a decision: {stay} messages in {len(left)} domains (top 15 below)"]
    for k, (n, sub) in sorted(left.items(), key=lambda kv: -kv[1][0])[:15]:
        lines.append(f"     {n:5}  {k}   e.g. {sub[:50]}")
    lines.append("  proposed destinations: " + ", ".join(f"{f.split('/')[-1]} {n}" for f, n in by_folder.most_common(8)))
    return "\n".join(lines)


def main():
    sec = ns.load_secrets()
    out = []
    # ---- Comcast
    import build_xfinity_rules as bx
    import archive_comcast_to_gmail as ac
    imap = ac.connect(ac.COMCAST_HOST, nc.COMCAST_USER, "Comcast", False) if False else None
    cc_stats = scan_comcast(sec, ["Inbox Archive", "Archive"])
    import export_gmail_old_mail as ex
    os.environ["GMAIL_PW"] = sec["gmail"]
    replied = bl.scan_sent(ex.connect(nc.GMAIL_USER, False))
    os.environ["COMCAST_PW"] = sec["comcast"]
    im = ac.connect(ac.COMCAST_HOST, nc.COMCAST_USER, "Comcast", False)
    valid = {s if isinstance(s, str) else s[0] for s in ac.list_folders(im)}
    own_rules = {k: bx.map_label(v) for k, v in nc.read_rule_file(nc.COMCAST_RULES).items()}
    own_over = {k: bx.map_label(v) for k, v in nc.read_decision_file(nc.COMCAST_DECISIONS, "label").items()}
    own_rules = {k: v for k, v in own_rules.items() if v}
    own_over = {k: v for k, v in own_over.items() if v}
    cc_res = propose(cc_stats, (own_rules, own_over), lambda t: bx.map_label(t) if t else None, valid,
                     lambda lab: bx.map_label(lab), replied)
    out.append(report("comcast", cc_stats, cc_res))
    # ---- M365
    import m365_file_mail as mf
    m_stats, paths = scan_m365(sec)
    own = (nc.read_rule_file(nc.M365_RULES), nc.read_decision_file(nc.M365_DECISIONS, "folder"))
    m_res = propose(m_stats, own, lambda t: t if t in paths else None, set(paths),
                    lambda lab: mf.LABEL_TO_FOLDER.get(lab))
    out.append(report("m365", m_stats, m_res))
    txt = "\n".join(out)
    open(os.path.join(OUT, "summary.txt"), "w", encoding="utf-8").write(txt)
    print(txt)
    print(f"\nFiles in {OUT}")


if __name__ == "__main__":
    main()
