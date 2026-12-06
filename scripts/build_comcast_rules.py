#!/usr/bin/env python3
"""
build_comcast_rules.py - READ-ONLY. The Comcast twin of build_label_rules.py. Safe to run at the same time as the
Gmail analysis (different account, different output folder). Nothing in Comcast is changed, moved or deleted.

It reads only headers (From, Subject, List-Unsubscribe, Precedence) of every message in every Comcast folder, plus the
To/Cc of your Sent folder, and proposes sender -> label rules with the same tiers as the Gmail script:

  TIER A  learned   senders whose mail you already filed in one of your Comcast folders (>= 90% of >= 3 messages), or a whole
                    non-public domain filed consistently. The label is the Comcast folder path (your Comcast folders already
                    follow the 5-Personal / 9-Archive style; check label_summary.csv).
  TIER B  heuristic job alerts, news, receipts/statements, notifications, other bulk, and people you have written to at public
                    addresses (same labels as the Gmail script).
  TIER C  needs you real correspondents and big senders nothing above can place -> needs_decision.csv (fill in 'label').

"Unfiled" = messages still in INBOX or in the "Inbox Archive" folder (where the inbox sweep moved them). Mail in your
other folders is already filed; Sent, Drafts, Trash, Junk/Bulk are ignored.

Writes to --out: filing_rules.txt, needs_decision.csv, filing_rules_review.csv, coverage_report.txt, label_summary.csv
(same formats as the Gmail script, so one filing step can use both).

Run (Comcast password needed; COMCAST_PW is used if set). Runs in parallel with the Gmail one:
  python build_comcast_rules.py --comcast-user <comcast address> --out {COMCAST_FILING}
Options: --min-count 3  --purity 0.9  --domain-min 5  --target 0.95  --max-decisions 1500  --visible
"""
import argparse
import csv
import email
import email.utils
import imaplib
import os
import re
import sys
import time
from collections import Counter, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import archive_comcast_to_gmail as ac
import build_label_rules as bl

imaplib._MAXLINE = 100_000_000
BATCH = 400
UNFILED_FOLDERS = {"INBOX", "Inbox Archive", "0 - Comcast email"}   # "0 - Comcast email" is a catch-all dump, not a category
# Your old Comcast folder names -> the current taxonomy labels (as used in Gmail). Anything not listed keeps its own path.
FOLDER_MAP = {
    "1 - Job Search 2024 (1)/Job Feeds": "6-Job Search/Job Feeds",
    "2 - Volunteer/2a - Compass Pro Bono": "2-Volunteer/Compass Pro Bono",
    "2 - Volunteer/2b - PDA": "2-Volunteer/PDA",
    "3 - Board Service/3b - Security Counsel": "2-Volunteer/Security Counsel",
    "3 - Board Service/3c - hucu": "2-Volunteer/Hucu.ai",
    "3 - Board Service/3d - InstaChart <withdrew>": "2-Volunteer/Archive/InstaChart (withdrew)",
    "99 - RedMane": "9-Archive & System/5-Legacy Archives/RedMane",
    "5-Personal/5-Travel/4a- Hawaii 2024 Trip": "9-Archive & System/5-Legacy Archives/Travel (legacy)/Hawaii 2024",
    "5-Personal/5-Travel/4b - Australia 2024 Trip": "9-Archive & System/5-Legacy Archives/Travel (legacy)/Australia 2024",
    "5-Personal/5-Travel/4c - Ecuador 2024 Trip CANCELED": "9-Archive & System/5-Legacy Archives/Travel (legacy)/Ecuador 2024 (canceled)",
    "5-Personal/5-Travel/4d - Africa 2020 Trip CANCELED": "9-Archive & System/5-Legacy Archives/Travel (legacy)/Africa 2020 (canceled)",
}
IGNORE = re.compile(r"^(sent|sent items|sent mail|drafts?|trash|deleted( items)?|junk|junk e-?mail|bulk( mail)?|spam|outbox|archive)$", re.I)
SENT = re.compile(r"^(sent|sent items|sent mail)$", re.I)


def list_folders(cc):
    typ, data = cc.list()
    names = []
    for line in data or []:
        if not isinstance(line, bytes):
            continue
        m = re.match(rb'\((.*?)\) "(.*?)" (.*)$', line)
        if not m or b"\\Noselect" in m.group(1):
            continue
        raw = m.group(3).decode("utf-8", "replace").strip()
        if raw.startswith('"') and raw.endswith('"'):
            raw = raw[1:-1].replace('\\"', '"').replace("\\\\", "\\")
        names.append(raw)
    return names


def sel(raw):
    return '"' + raw.replace("\\", "\\\\").replace('"', '\\"') + '"'


def fetch_headers(cc, raw, fields):
    """Yield header bytes for every message in a folder; reconnects on drops. Returns nothing for unreadable folders."""
    typ, _ = cc.select(sel(raw), readonly=True)
    if typ != "OK":
        print(f"  cannot open {bl.prettify(raw)}; skipped")
        return
    typ, data = cc.uid("SEARCH", None, "ALL")
    uids = data[0].split() if typ == "OK" and data and data[0] else []
    print(f"{bl.prettify(raw)}: {len(uids)} messages ...", flush=True)
    for i in range(0, len(uids), BATCH):
        chunk = b",".join(uids[i:i + BATCH]).decode()
        res = None
        for attempt in range(4):
            try:
                cc = ac.live(cc, force=(attempt > 0))
                if attempt > 0:
                    cc.select(sel(raw), readonly=True)
                typ, res = cc.uid("FETCH", chunk, f"(UID BODY.PEEK[HEADER.FIELDS ({fields})])")
                if typ == "OK":
                    break
            except (imaplib.IMAP4.abort, OSError):
                time.sleep(3)
        else:
            sys.exit("Repeated connection errors; nothing was changed. Run again.")
        for part in res or []:
            if isinstance(part, tuple):
                yield part[1]


def main():
    ap = argparse.ArgumentParser(description="Read-only: analyse Comcast mail and propose filing rules with coverage.")
    ap.add_argument("--comcast-user", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--min-count", type=int, default=3)
    ap.add_argument("--purity", type=float, default=0.9)
    ap.add_argument("--domain-min", type=int, default=5)
    ap.add_argument("--target", type=float, default=0.95)
    ap.add_argument("--max-decisions", type=int, default=1500)
    ap.add_argument("--visible", action="store_true")
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    me = set(bl.ME) | {a.comcast_user.lower()}

    cc = ac.connect(ac.COMCAST_HOST, a.comcast_user, "Comcast", a.visible)
    folders = list_folders(cc)
    print("Folders:", ", ".join(bl.prettify(f) for f in folders), flush=True)

    replied = set()
    for raw in folders:
        if SENT.match(raw):
            for hdr in fetch_headers(cc, raw, "TO CC"):
                msg = email.message_from_bytes(hdr)
                for h in (msg.get_all("To") or []) + (msg.get_all("Cc") or []):
                    for _n, ad in email.utils.getaddresses([bl.decode_hdr(h)]):
                        if ad:
                            replied.add(ad.lower())
    print(f"{len(replied)} distinct addresses you have written to", flush=True)

    stats = defaultdict(lambda: {"n": 0, "unfiled": 0, "inbox_unfiled": 0, "bulk": 0, "receipt": 0, "subj": []})
    label_senders = defaultdict(list)
    tot = {"all": 0, "filed": 0, "unfiled": 0, "mine": 0, "inbox_unfiled": 0}
    for raw in folders:
        name = bl.prettify(raw)
        unfiled_folder = raw in UNFILED_FOLDERS or name in UNFILED_FOLDERS
        if not unfiled_folder and IGNORE.match(name.split("/")[-1]):
            continue
        for hdr in fetch_headers(cc, raw, "FROM SUBJECT LIST-UNSUBSCRIBE PRECEDENCE"):
            msg = email.message_from_bytes(hdr)
            addr = (email.utils.parseaddr(bl.decode_hdr(msg.get("From")))[1] or "").lower().strip()
            subj = bl.decode_hdr(msg.get("Subject"))
            tot["all"] += 1
            if not addr or addr in me:
                tot["mine"] += 1
                continue
            s = stats[addr]
            s["n"] += 1
            s["bulk"] += 1 if (msg.get("List-Unsubscribe") or msg.get("Precedence", "").strip().lower() in ("bulk", "list", "junk")) else 0
            s["receipt"] += 1 if bl.RECEIPT_SUBJ.search(subj) else 0
            if unfiled_folder:
                tot["unfiled"] += 1
                s["unfiled"] += 1
                if name == "INBOX" or raw == "INBOX":
                    s["inbox_unfiled"] += 1
                    tot["inbox_unfiled"] += 1
                if len(s["subj"]) < 2:
                    s["subj"].append(subj[:80])
            else:
                tot["filed"] += 1
                label_senders[FOLDER_MAP.get(name, name)].append(addr)

    addr_rules, dom_rules = bl.learn(label_senders, a.min_count, a.purity, a.domain_min)
    final_addr, final_dom = {}, {}
    for d, (lab, total, p) in dom_rules.items():
        final_dom[d] = (lab, "A", total)
    for ad, (lab, total, p) in addr_rules.items():
        d = ad.split("@")[-1]
        if d in final_dom and final_dom[d][0] == lab:
            continue
        final_addr[ad] = (lab, "A", total)

    review, tierC = [], []
    for ad, s in stats.items():
        if s["unfiled"] == 0 and ad not in final_addr:
            continue
        rule = final_addr.get(ad) or final_dom.get(ad.split("@")[-1])
        if rule:
            lab, t, why = rule[0], "A", "learned from your Comcast folders"
        else:
            h = bl.heuristic(ad, s, replied)
            if h:
                lab, why, t = h[0], h[1], "B"
                final_addr[ad] = (lab, "B", s["unfiled"])
            else:
                lab, t, why = "", "C", "needs your decision"
                tierC.append((ad, s))
        review.append([ad, s["n"], s["unfiled"], s["inbox_unfiled"], lab, t, why, " | ".join(s["subj"])])

    dom_votes = defaultdict(Counter)
    for ad, (lab, t, w) in final_addr.items():
        if t == "B":
            dom_votes[ad.split("@")[-1]][lab] += w
    for d, c in dom_votes.items():
        lab, w = c.most_common(1)[0]
        n_senders = sum(1 for ad, (l2, t2, _w) in final_addr.items() if t2 == "B" and ad.endswith("@" + d))
        if d not in bl.PUBLIC and d not in final_dom and w / sum(c.values()) >= 0.9 and n_senders >= 2:
            final_dom[d] = (lab, "B", sum(c.values()))
            for ad in [x for x, (l2, t2, _w) in final_addr.items() if t2 == "B" and x.endswith("@" + d) and l2 == lab]:
                del final_addr[ad]

    unfiled = tot["unfiled"] or 1
    covA = covB = covC = 0
    for ad, s in stats.items():
        r = final_addr.get(ad) or final_dom.get(ad.split("@")[-1])
        if r and s["unfiled"]:
            if r[1] == "A":
                covA += s["unfiled"]
            else:
                covB += s["unfiled"]
    tierC.sort(key=lambda x: -x[1]["unfiled"])
    needed, cum = [], covA + covB
    for ad, s in tierC:
        if cum / unfiled >= a.target or len(needed) >= a.max_decisions:
            break
        needed.append((ad, s))
        cum += s["unfiled"]
        covC += s["unfiled"]
    tail = unfiled - covA - covB - covC

    P = lambda n: os.path.join(a.out, n)
    with open(P("filing_rules.txt"), "w", encoding="utf-8") as f:
        f.write("# Comcast filing rules. Format:  from:<address or domain> => <label>    # tier, unfiled messages it covers\n")
        f.write("# Tier A = learned from your Comcast folders. Tier B = heuristic. Edit or delete freely.\n")
        f.write(f"# NEW labels that will be created: {bl.L_RECEIPT} ; {bl.L_NOTIF}\n")
        rows = [(lab, "from:" + d, t, n) for d, (lab, t, n) in final_dom.items()] + \
               [(lab, "from:" + ad, t, n) for ad, (lab, t, n) in final_addr.items()]
        for lab, key, t, n in sorted(rows, key=lambda r: (r[0], -r[3])):
            f.write(f"{key} => {lab}    # {t}, {n} msgs\n")
    with open(P("needs_decision.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["sender", "unfiled_messages", "in_inbox", "label", "sample_subjects"])
        for ad, s in needed:
            w.writerow([ad, s["unfiled"], s["inbox_unfiled"], "", " | ".join(s["subj"])])
    review.sort(key=lambda r: -r[2])
    with open(P("filing_rules_review.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["sender", "messages", "unfiled", "in_inbox_unfiled", "proposed_label", "tier", "reason", "samples"])
        w.writerows(review)
    with open(P("label_summary.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["comcast_folder", "messages", "distinct_senders"])
        for k, v in sorted(label_senders.items(), key=lambda kv: -len(kv[1])):
            w.writerow([k, len(v), len(set(v))])

    pct = lambda x: f"{100 * x / unfiled:.1f}%"
    lines = [
        f"Comcast: {tot['all']} messages read; from you: {tot['mine']}; already in your folders: {tot['filed']}; "
        f"unfiled (INBOX + Inbox Archive): {tot['unfiled']} (still in INBOX: {tot['inbox_unfiled']}).",
        f"Rules: {len(final_dom)} domain + {len(final_addr)} address rules.",
        f"Unfiled mail covered by tier A (learned):    {covA:7} ({pct(covA)})",
        f"Unfiled mail covered by tier B (heuristic):  {covB:7} ({pct(covB)})",
        f"Covered automatically (A+B):                 {covA + covB:7} ({pct(covA + covB)})",
        f"Needs your decision to reach {int(a.target * 100)}%: {len(needed)} senders = {covC} more messages -> would total {pct(covA + covB + covC)}",
        f"Long tail left unfiled (not worth a rule):   {tail:7} ({pct(tail)})",
    ]
    with open(P("coverage_report.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    print("\n" + "\n".join(lines))
    print(f"\nFiles in {a.out}. Nothing was changed in Comcast.")


if __name__ == "__main__":
    main()
