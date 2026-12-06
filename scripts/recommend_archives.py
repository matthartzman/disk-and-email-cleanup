#!/usr/bin/env python3
"""
recommend_archives.py - READ-ONLY. For what is STILL in the archive folders (after the rules and the spam list), recommends a folder
per sender using: (1) where that sender's mail already lives in your other folders, (2) subject/domain keywords matching your
folder names, (3) bulk/never-replied signals. Writes {NIGHTLY}\\archive_analysis\\recommended_comcast.csv and recommended_m365.csv
(columns: key, messages, recommended_folder, confidence, reason, samples, folder  <- type YOUR choice in 'folder', or TRASH) + recommend_summary.txt.
Changes nothing.
"""
import os as _cp_os
import sys as _cp_sys
_cp_sys.path.insert(0, _cp_os.path.dirname(_cp_os.path.abspath(__file__)))
from cleanup_paths import COMCAST_FILING, NIGHTLY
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
import analyze_archives as aa

OUT = rf"{NIGHTLY}\archive_analysis"
PUBLIC = bl.PUBLIC


def key_of(ad):
    dom = ad.split("@")[-1]
    return ad if dom in PUBLIC else dom


def known_dom_folders(items):
    """items: iterable of (addr, folder) -> {key: Counter(folder)}"""
    d = defaultdict(Counter)
    for ad, f in items:
        d[key_of(ad)][f] += 1
    return d


def best_from_history(k, hist):
    c = hist.get(k)
    if not c:
        return None
    f, n = c.most_common(1)[0]
    tot = sum(c.values())
    if n / tot >= 0.6 and n >= 2:
        return f, f"{n} of {tot} messages from this sender are already filed there"
    return None


def recommend(k, s, hist, kw, valid, replied, newsfolder, newsreason="never written to them / automated"):
    h = best_from_history(k, hist)
    if h and h[0] in valid:
        return h[0], "high", h[1]
    text = (k + " " + " ".join(s["subjects"])).lower()
    for rx, folder, why in kw:
        if re.search(rx, text, re.I) and folder in valid:
            return folder, "medium", f"keyword '{why}' in sender/subjects"
    if k.split("@")[-1] not in PUBLIC and "@" not in k and k not in {x.split("@")[-1] for x in replied} and s["n"] >= 2:
        return newsfolder, "low", newsreason
    return None, "", "person / one-off: leave in Archive"


def collect(stats_msgs):
    stats = defaultdict(lambda: {"n": 0, "subjects": []})
    for ad, subj in stats_msgs:
        s = stats[key_of(ad)]
        s["n"] += 1
        if len(s["subjects"]) < 3 and subj:
            s["subjects"].append(subj[:60])
    return stats


def write(name, stats, recs):
    path = os.path.join(OUT, f"recommended_{name}.csv")
    cov = Counter()
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["key", "messages", "recommended_folder", "confidence", "reason", "samples", "folder"])
        for k, s in sorted(stats.items(), key=lambda kv: -kv[1]["n"]):
            fo, conf, why = recs[k]
            if fo:
                cov[conf] += s["n"]
            w.writerow([k, s["n"], fo or "(leave in Archive)", conf, why, " | ".join(s["subjects"]), ""])
    tot = sum(s["n"] for s in stats.values())
    return tot, cov, path


def main():
    sec = ns.load_secrets()
    import export_gmail_old_mail as ex
    os.environ["GMAIL_PW"] = sec["gmail"]
    replied = bl.scan_sent(ex.connect(nc.GMAIL_USER, False))
    lines = []

    # ------------------------------------------------------------------ Comcast
    import archive_comcast_to_gmail as ac
    import build_xfinity_rules as bx
    os.environ["COMCAST_PW"] = sec["comcast"]
    im = ac.connect(ac.COMCAST_HOST, nc.COMCAST_USER, "Comcast", False)
    valid = {s if isinstance(s, str) else s[0] for s in ac.list_folders(im)}
    NEWS = "9-Archive & System/3-Newsletters & Notifications"
    hist_items, arch_msgs = [], []
    for f in sorted(valid):
        if f in ("INBOX", "Trash", "Junk", "Drafts", "Sent", "0 - Comcast email") or f.endswith("Legacy Archives"):
            continue
        im = ac.live(im)
        typ, _ = im.select(ac.q(f), readonly=True)
        if typ != "OK":
            continue
        typ, d = im.uid("SEARCH", None, "ALL")
        uids = d[0].split() if typ == "OK" and d and d[0] else []
        if f == NEWS or not uids:
            continue                                    # news folder says nothing about topic
        is_arch = f in ("Inbox Archive", "Archive")
        print(f"Comcast {f}: {len(uids)}", flush=True)
        for i in range(0, len(uids), 300):
            chunk = b",".join(uids[i:i + 300]).decode()
            im = ac.live(im)
            typ, data = im.uid("FETCH", chunk, "(BODY.PEEK[HEADER.FIELDS (FROM SUBJECT)])")
            for part in data or []:
                if isinstance(part, tuple):
                    m = email.message_from_bytes(part[1])
                    ad = nc.addr_of(aa.dh(m.get("From")))
                    if not ad:
                        continue
                    if is_arch:
                        arch_msgs.append((ad, aa.dh(m.get("Subject"))))
                    else:
                        hist_items.append((ad, f))
    hist = known_dom_folders(hist_items)
    kw = [(r"hawaii|maui|kauai|aloha", "5-Personal/5-Travel/4a- Hawaii 2024 Trip", "Hawaii"),
          (r"australia|sydney|qantas", "5-Personal/5-Travel/4b - Australia 2024 Trip", "Australia"),
          (r"ecuador|quito|galapagos", "5-Personal/5-Travel/4c - Ecuador 2024 Trip CANCELED", "Ecuador"),
          (r"africa|safari|tanzania|kenya", "5-Personal/5-Travel/4d - Africa 2020 Trip CANCELED", "Africa"),
          (r"hucu", "3 - Board Service/3c - hucu", "hucu"),
          (r"instachart", "3 - Board Service/3d - InstaChart <withdrew>", "InstaChart"),
          (r"security counsel", "3 - Board Service/3b - Security Counsel", "Security Counsel"),
          (r"compass|pro bono", "2 - Volunteer/2a - Compass Pro Bono", "Compass"),
          (r"\bpda\b|professional development alliance", "2 - Volunteer/2b - PDA", "PDA"),
          (r"redmane", "99 - RedMane", "RedMane"),
          (r"genealog|ancestry|family tree|reunion", "5-Personal/3-Family & Genealogy", "genealogy"),
          (r"receipt|parking|your order|order confirmation|booking|reservation|itinerary", "5-Personal/6-Home & Lifestyle/Receipts", "receipt/order/reservation"),
          (r"statement|1099|tax|invoice|payment due|bank|vanguard|fidelity|etrade|insurance", "5-Personal/1-Finance & Taxes", "finance"),
          (r"job alert|jobs? for you|hiring|recruit", "1 - Job Search 2024 (1)/Job Feeds", "job alert")]
    stats = collect(arch_msgs)
    recs = {k: recommend(k, s, hist, kw, valid, replied, NEWS) for k, s in stats.items()}
    # drop what the existing rules + spam list already handle (so we only list what is truly left)
    rules = {k: bx.map_label(v) for k, v in nc.read_rule_file(nc.COMCAST_RULES).items()}
    trash = nc.load_trash(str(COMCAST_FILING / "trash_domains.txt"))
    left = {k: s for k, s in stats.items() if not (nc.resolve(k, {a: 1 for a in rules if rules[a]}) or nc.is_trash(k if "@" in k else "x@" + k, trash))}
    tot, cov, path = write("comcast", left, recs)
    lines.append(f"== COMCAST archive folders: {tot} messages with no rule and not on the spam list, {len(left)} senders ==")
    lines.append(f"   recommended folder: high {cov['high']}, medium {cov['medium']}, low {cov['low']} msgs; the rest stay (people / one-offs)")
    lines.append(f"   -> {path}")

    # ------------------------------------------------------------------ M365
    import m365_inbox_sweep as ms
    import m365_file_mail as mf
    token = ns.m365_refresh(sec)
    G = ms.GRAPH
    paths, _ = mf.get_tree(token)
    hist_items, arch_msgs = [], []
    skip = {"0-Clients", "1-Channels", "2-Volunteer", "4-Hartzman Partners LLC", "8-Inbox", "9-Archive & System"}
    for fpath, fid in paths.items():
        if fpath in skip or fpath.startswith("9-Archive & System/3-Newsletters") or fpath.split("/")[0].lower() in (
                "archive", "sent items", "old sent", "old inbox", "deleted items", "inbox", "junk email", "drafts"):
            continue
        url = f"{G}/me/mailFolders/{fid}/messages?$top=100&$select=from"
        while url:
            d = ms.http("GET", url, token)
            for m in d.get("value", []):
                ad = ((m.get("from") or {}).get("emailAddress", {}).get("address") or "").lower()
                if ad:
                    hist_items.append((ad, fpath))
            url = d.get("@odata.nextLink")
    url = f"{G}/me/mailFolders/archive/messages?$top=100&$select=from,subject"
    while url:
        d = ms.http("GET", url, token)
        for m in d.get("value", []):
            ad = ((m.get("from") or {}).get("emailAddress", {}).get("address") or "").lower()
            if ad:
                arch_msgs.append((ad, m.get("subject") or ""))
        url = d.get("@odata.nextLink")
    hist = known_dom_folders(hist_items)
    mkw = [(r"orion3|baker tilly|bakertilly", "1-Channels/Orion3", "Orion3"),
           (r"it ?ally|itally|\btap\b|tom painter", "1-Channels/IT Ally", "IT Ally"),
           (r"truebridge", "1-Channels/TrueBridge", "TrueBridge"),
           (r"global advisory|\bgaa\b", "1-Channels/Global Advisory Alliance", "Global Advisory Alliance"),
           (r"trivista", "1-Channels/TriVista", "TriVista"),
           (r"metaexperts", "1-Channels/MetaExperts", "MetaExperts"),
           (r"clear spring|\bcsh\b|guidehealth|guide health", "0-Clients/Clear Spring Health", "Clear Spring Health"),
           (r"hucu", "0-Clients/hucu.ai", "hucu"),
           (r"\bcap\b", "0-Clients/CAP", "CAP"),
           (r"\bpda\b|compass", "2-Volunteer/PDA", "PDA/Compass"),
           (r"invoice|receipt|payment|billing", "4-Hartzman Partners LLC/4-Finance & Invoices", "invoice/receipt"),
           (r"insurance|policy|coverage", "4-Hartzman Partners LLC/2-Insurance", "insurance"),
           (r"\btax|accounting|bookkeep|1099|k-1", "4-Hartzman Partners LLC/3-Taxes & Accounting", "tax/accounting"),
           (r"webinar|newsletter|weekly update|roundtable|summit|register now", "9-Archive & System/3-Newsletters & Notifications/Newsletters", "webinar/newsletter")]
    stats = collect(arch_msgs)
    NEWS_M = "9-Archive & System/3-Newsletters & Notifications/Newsletters"
    recs = {k: recommend(k, s, hist, mkw, set(paths), replied, NEWS_M) for k, s in stats.items()}
    rules, over = nc.read_rule_file(nc.M365_RULES), nc.read_decision_file(nc.M365_DECISIONS, "folder")
    left = {k: s for k, s in stats.items() if not nc.pick(k if "@" in k else "x@" + k, over, rules)}
    # M365 'low' (never-written-to) is not meaningful for client mail: suppress low confidence
    for k, (fo, conf, why) in list(recs.items()):
        if conf == "low":
            recs[k] = (None, "", "person / one-off: leave in Archive")
    tot, cov, path = write("m365", left, recs)
    lines.append(f"\n== M365 Archive: {tot} messages with no rule, {len(left)} senders ==")
    lines.append(f"   recommended folder: high {cov['high']}, medium {cov['medium']} msgs; the rest stay (people / one-offs)")
    lines.append(f"   -> {path}")
    txt = "\n".join(lines)
    open(os.path.join(OUT, "recommend_summary.txt"), "w", encoding="utf-8").write(txt)
    sys.stdout.buffer.write((txt + "\n").encode("utf-8", "replace"))


if __name__ == "__main__":
    main()
