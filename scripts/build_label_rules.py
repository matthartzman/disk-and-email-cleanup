#!/usr/bin/env python3
"""
build_label_rules.py - READ-ONLY analysis of ALL your Gmail mail that proposes filing rules (sender -> label) and
measures how much of your unfiled mail they would cover. Nothing in Gmail is changed, moved or labelled.

One pass over All Mail reads only headers (From, Subject, List-Unsubscribe, Precedence) and each message's labels,
plus the To/Cc of your Sent mail (to recognise real correspondents). Then it assigns every sender a proposed label:

  TIER A  learned   senders whose mail you already filed under one taxonomy label (>= 90% of >= 3 messages),
                    or a whole non-public domain that is consistently filed one way.
  TIER B  heuristic bulk/automated mail:
                      job-alert senders                      -> 6-Job Search/Job Feeds
                      news / Substack / magazines            -> 9-Archive & System/3-Newsletters & Notifications/News & Substack
                      receipts, invoices, statements, tax    -> 9-Archive & System/3-Newsletters & Notifications/Receipts & Statements  (NEW label)
                      other automated / noreply / alerts     -> 9-Archive & System/3-Newsletters & Notifications/Notifications  (NEW label)
                      other bulk (has List-Unsubscribe)      -> 9-Archive & System/3-Newsletters & Notifications/Promos
                    and people you have written to at a public address (gmail, icloud, ...) -> 5-Personal
  TIER C  needs you  real correspondents at business domains and high-volume senders nothing above can place:
                    listed in needs_decision.csv (biggest first) with a blank 'label' column for you to fill in.

Messages that are already labelled, and mail from yourself, are not counted as "unfiled".

Writes to --out:
  filing_rules.txt        tier A + B rules, one per line:  from:<address or domain> => <label>    # tier, count   (edit freely)
  needs_decision.csv      tier C senders, biggest first, enough to take coverage past the target; fill in 'label'
  filing_rules_review.csv every sender: counts, proposed label, tier, reason, sample subjects
  coverage_report.txt     the coverage numbers (also printed)
  label_summary.csv       messages and distinct senders per taxonomy label

Run (Gmail app password needed; GMAIL_PW is used if set). About 15 to 30 minutes for ~190,000 messages:
  python build_label_rules.py --gmail-user you@gmail.com --out {GMAIL_FILING}
Options: --min-count 3  --purity 0.9  --domain-min 5  --target 0.95  --max-decisions 1500  --visible
"""
import argparse
import csv
import email
import email.header
import email.utils
import imaplib
import os
import re
import sys
import time
from collections import Counter, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from cleanup_paths import addr
import export_gmail_old_mail as ex   # connect, live, parse_labels, ALL_MAIL

imaplib._MAXLINE = 100_000_000
BATCH = 500
NOTIF = "9-Archive & System/3-Newsletters & Notifications"
L_PROMO = NOTIF + "/Promos"
L_NEWS = NOTIF + "/News & Substack"
L_RECEIPT = NOTIF + "/Receipts & Statements"
L_NOTIF = NOTIF + "/Notifications"
L_JOBS = "6-Job Search/Job Feeds"
L_PERSONAL = "5-Personal"
BUCKETS = {L_PROMO, L_NEWS}
NEW_LABELS = {L_RECEIPT, L_NOTIF}
SKIP_PREFIX = ("9-Archive & System/5-Legacy Archives/Comcast Mail (legacy)",)
SKIP_EXACT = {"9-Archive & System", "2-Volunteer", "8-Inbox/5-Respond", "8-Inbox/7-Waiting On"}
PUBLIC = {"gmail.com", "googlemail.com", "comcast.net", "outlook.com", "hotmail.com", "live.com", "yahoo.com",
          "icloud.com", "me.com", "aol.com", "msn.com", "att.net", "sbcglobal.net", "verizon.net", "protonmail.com"}
ME = {addr('gmail'), addr('comcast'), addr('work')}
JOB_DOMAINS = ("jobleads.com", "theladders.com", "ladders.com", "indeed.com", "glassdoor.com", "ziprecruiter.com",
               "monster.com", "execthread.com", "simplyhired.com", "careerbuilder.com", "joinhandshake.com")
JOB_ADDR = re.compile(r"(jobalert|jobs-listings|jobs-noreply|job-alert|jobs@|jobmatch)", re.I)
NEWS_DOMAINS = ("substack.com", "nytimes.com", "nytdirect", "economist.com", "wsj.com", "medium.com", "flipboard.com",
                "morningbrew.com", "join1440.com", "pitchbook.com", "bloomberg.com", "ft.com", "hbr.org", "mckinsey.com",
                "smartasset.com", "quora.com", "washingtonpost.com", "forbes.com", "cnbc.com", "axios.com", "theatlantic.com",
                "newyorker.com", "fastcompany.com", "wired.com", "techcrunch.com", "theinformation.com", "hbsp.harvard.edu")
NOTIF_DOMAINS = ("facebookmail.com", "twitter.com", "x.com", "nextdoor.com", "github.com", "usps.com", "zoom.us",
                 "calendly.com", "docusign.net", "docusign.com", "dropbox.com", "slack.com", "atlassian.com", "asana.com",
                 "linkedin.com", "google.com", "youtube.com", "paypal.com", "venmo.com", "uber.com", "lyft.com",
                 "amazon.com", "apple.com", "ups.com", "fedex.com", "stripe.com", "intuit.com", "gusto.com")
NOREPLY = re.compile(r"(no-?reply|do-?not-?reply|notification|alerts?@|billing|receipts?@|orders?@|statements?@|"
                     r"invoice|support@|mailer|bounce|updates?@|info@|news@|newsletter|digest|marketing)", re.I)
RECEIPT_SUBJ = re.compile(r"receipt|invoice|statement|confirmation|itinerary|your order|booking|tax|payment|"
                          r"renewal|1099|w-?2|e-?bill|autopay", re.I)


def decode_hdr(v):
    if not v:
        return ""
    try:
        return str(email.header.make_header(email.header.decode_header(v))).replace("\r", " ").replace("\n", " ")
    except Exception:
        return str(v)[:200]


def prettify(name):
    return name.replace("&-", "&")


def is_skipped_label(p):
    return p.startswith("\\") or p in SKIP_EXACT or any(p.startswith(s) for s in SKIP_PREFIX)


def iter_fetch(imap, folder_sel, uids, items):
    """Yield (blob, hdr) for every message in uids; reconnects on drops."""
    for i in range(0, len(uids), BATCH):
        chunk = b",".join(uids[i:i + BATCH]).decode()
        data = None
        for attempt in range(4):
            try:
                imap = ex.live(imap, force=(attempt > 0))
                if attempt > 0:
                    imap.select(folder_sel, readonly=True)
                typ, data = imap.uid("FETCH", chunk, items)
                if typ == "OK":
                    break
            except (imaplib.IMAP4.abort, OSError):
                time.sleep(3)
        else:
            sys.exit("Repeated connection errors; nothing was changed. Run again.")
        j = 0
        while j < len(data):
            part = data[j]
            if isinstance(part, tuple):
                meta, hdr = part
                tail = data[j + 1] if j + 1 < len(data) and isinstance(data[j + 1], bytes) else b""
                blob = meta + b" " + tail
                j += 2 if tail else 1
            else:
                blob, hdr = (part if isinstance(part, bytes) else b""), b""
                j += 1
            if isinstance(blob, bytes) and re.search(rb"UID \d+", blob):
                yield blob, hdr
        yield None, (i + BATCH, len(uids))   # progress marker


def scan_sent(gm):
    """Addresses you have written to (To/Cc of Sent Mail)."""
    sel = '"[Gmail]/Sent Mail"'
    typ, _ = gm.select(sel, readonly=True)
    out = set()
    if typ != "OK":
        print("  cannot open Sent Mail; correspondents will not be detected")
        return out
    typ, data = gm.uid("SEARCH", None, "ALL")
    uids = data[0].split() if typ == "OK" and data and data[0] else []
    print(f"Sent Mail: {len(uids)} messages. Reading recipients ...", flush=True)
    for blob, hdr in iter_fetch(gm, sel, uids, "(UID BODY.PEEK[HEADER.FIELDS (TO CC)])"):
        if blob is None:
            continue
        msg = email.message_from_bytes(hdr)
        for h in (msg.get_all("To") or []) + (msg.get_all("Cc") or []):
            for _n, a in email.utils.getaddresses([decode_hdr(h)]):
                if a:
                    out.add(a.lower())
    print(f"  {len(out)} distinct addresses you have written to", flush=True)
    return out


def scan_all(gm):
    """Returns (stats, label_senders, totals). stats[sender] = dict."""
    sel = '"' + ex.ALL_MAIL + '"'
    typ, _ = gm.select(sel, readonly=True)
    if typ != "OK":
        sys.exit("Cannot open All Mail.")
    typ, data = gm.uid("SEARCH", None, "ALL")
    uids = data[0].split() if typ == "OK" and data and data[0] else []
    print(f"All Mail: {len(uids)} messages. Reading headers ...", flush=True)
    stats = defaultdict(lambda: {"n": 0, "unfiled": 0, "inbox_unfiled": 0, "bulk": 0, "receipt": 0, "subj": []})
    label_senders = defaultdict(list)
    tot = {"all": 0, "filed": 0, "unfiled": 0, "mine": 0, "inbox_unfiled": 0}
    items = ("(UID X-GM-LABELS BODY.PEEK[HEADER.FIELDS (FROM SUBJECT LIST-UNSUBSCRIBE PRECEDENCE)])")
    done = 0
    for blob, hdr in iter_fetch(gm, sel, uids, items):
        if blob is None:
            done = hdr[0]
            if (done // BATCH) % 20 == 0:
                print(f"  {min(done, len(uids))}/{len(uids)}", flush=True)
            continue
        msg = email.message_from_bytes(hdr)
        addr = (email.utils.parseaddr(decode_hdr(msg.get("From")))[1] or "").lower().strip()
        subj = decode_hdr(msg.get("Subject"))
        raw_labels = ex.parse_labels(blob)
        labels = [prettify(x) for x in raw_labels]
        inbox = any(x in ("\\Inbox", "Inbox") for x in labels)
        tax = [x for x in labels if not is_skipped_label(x)]
        tot["all"] += 1
        if not addr or addr in ME:
            tot["mine"] += 1
            continue
        s = stats[addr]
        s["n"] += 1
        bulk = bool(msg.get("List-Unsubscribe")) or (msg.get("Precedence", "").strip().lower() in ("bulk", "list", "junk"))
        s["bulk"] += 1 if bulk else 0
        s["receipt"] += 1 if RECEIPT_SUBJ.search(subj) else 0
        if tax:
            tot["filed"] += 1
            for lab in tax:
                if lab not in BUCKETS:
                    label_senders[lab].append(addr)
        else:
            tot["unfiled"] += 1
            s["unfiled"] += 1
            if inbox:
                s["inbox_unfiled"] += 1
                tot["inbox_unfiled"] += 1
            if len(s["subj"]) < 2:
                s["subj"].append(subj[:80])
    return stats, label_senders, tot


def learn(label_senders, min_count, purity, domain_min):
    """label_senders: {label: [addr, ...]}. Returns (address_rules, domain_rules) as {key: (label, total, purity)}."""
    by_sender = defaultdict(Counter)
    for label, addrs in label_senders.items():
        for a in addrs:
            if a not in ME:
                by_sender[a][label] += 1
    addr_rules, dom_rules = {}, {}
    for a, c in by_sender.items():
        total = sum(c.values())
        top, n = c.most_common(1)[0]
        if total >= min_count and n / total >= purity:
            addr_rules[a] = (top, total, n / total)
    by_dom = defaultdict(Counter)
    for a, c in by_sender.items():
        d = a.split("@")[-1]
        if d not in PUBLIC:
            for label, n in c.items():
                by_dom[d][label] += n
    for d, c in by_dom.items():
        total = sum(c.values())
        top, n = c.most_common(1)[0]
        if total >= domain_min and n / total >= purity:
            dom_rules[d] = (top, total, n / total)
    return addr_rules, dom_rules


def heuristic(addr, s, replied):
    """Return (label, reason) for a sender, or None."""
    dom = addr.split("@")[-1]
    n = max(s["n"], 1)
    bulk_frac = s["bulk"] / n
    receipt_frac = s["receipt"] / n
    if any(dom == d or dom.endswith("." + d) for d in JOB_DOMAINS) or (dom.endswith("linkedin.com") and JOB_ADDR.search(addr)):
        return L_JOBS, "job-alert sender"
    if any(d in dom or d in addr for d in NEWS_DOMAINS) and (bulk_frac >= 0.5 or NOREPLY.search(addr)):
        return L_NEWS, "news/newsletter sender"
    if bulk_frac >= 0.5 or NOREPLY.search(addr) or any(dom == d or dom.endswith("." + d) for d in NOTIF_DOMAINS):
        if receipt_frac >= 0.3:
            return L_RECEIPT, "automated, receipt/statement-like subjects"
        if bulk_frac >= 0.5 and not any(dom == d or dom.endswith("." + d) for d in NOTIF_DOMAINS) and not re.search(r"no-?reply|notification|alert|billing", addr, re.I):
            return L_PROMO, "bulk mail (List-Unsubscribe)"
        return L_NOTIF, "automated/notification sender"
    if addr in replied and dom in PUBLIC:
        return L_PERSONAL, "you have written to this person at a public address"
    return None


def main():
    ap = argparse.ArgumentParser(description="Read-only: analyse all Gmail and propose filing rules with coverage.")
    ap.add_argument("--gmail-user", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--min-count", type=int, default=3)
    ap.add_argument("--purity", type=float, default=0.9)
    ap.add_argument("--domain-min", type=int, default=5)
    ap.add_argument("--target", type=float, default=0.95, help="coverage of unfiled mail to reach with tiers A+B+C")
    ap.add_argument("--max-decisions", type=int, default=1500)
    ap.add_argument("--visible", action="store_true")
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)

    gm = ex.connect(a.gmail_user, a.visible)
    replied = scan_sent(gm)
    gm = ex.live(gm)
    stats, label_senders, tot = scan_all(gm)

    addr_rules, dom_rules = learn(label_senders, a.min_count, a.purity, a.domain_min)
    final_addr, final_dom, tier = {}, {}, {}
    for d, (lab, total, p) in dom_rules.items():
        final_dom[d] = (lab, "A", total)
    for ad, (lab, total, p) in addr_rules.items():
        if ad.split("@")[-1] in final_dom and final_dom[ad.split("@")[-1]][0] == lab:
            continue   # covered by the domain rule
        final_addr[ad] = (lab, "A", total)

    review, tierC = [], []
    for ad, s in stats.items():
        if s["unfiled"] == 0 and ad not in final_addr:
            continue
        dom = ad.split("@")[-1]
        rule = final_addr.get(ad) or final_dom.get(dom)
        if rule:
            lab, t, why = rule[0], "A", "learned from existing labels"
        else:
            h = heuristic(ad, s, replied)
            if h:
                lab, why, t = h[0], h[1], "B"
                final_addr[ad] = (lab, "B", s["unfiled"])
            else:
                lab, t, why = "", "C", "needs your decision"
                tierC.append((ad, s))
        review.append([ad, s["n"], s["unfiled"], s["inbox_unfiled"], lab, t, why, " | ".join(s["subj"])])

    # collapse tier-B bulk senders into domain rules where a domain is consistently one label (shorter rule file)
    dom_votes = defaultdict(Counter)
    for ad, (lab, t, w) in final_addr.items():
        if t == "B":
            dom_votes[ad.split("@")[-1]][lab] += w
    for d, c in dom_votes.items():
        lab, w = c.most_common(1)[0]
        n_senders = sum(1 for ad, (l2, t2, _w) in final_addr.items() if t2 == "B" and ad.endswith("@" + d))
        if d not in PUBLIC and d not in final_dom and w / sum(c.values()) >= 0.9 and n_senders >= 2:
            final_dom[d] = (lab, "B", sum(c.values()))
            for ad in [x for x, (l2, t2, _w) in final_addr.items() if t2 == "B" and x.endswith("@" + d) and l2 == lab]:
                del final_addr[ad]

    def rule_for(ad):
        return final_addr.get(ad) or final_dom.get(ad.split("@")[-1])

    unfiled = tot["unfiled"] or 1
    covA = covB = covC = 0
    inbox_cov = 0
    for ad, s in stats.items():
        r = rule_for(ad)
        if r and s["unfiled"]:
            if r[1] == "A":
                covA += s["unfiled"]
            else:
                covB += s["unfiled"]
            inbox_cov += s["inbox_unfiled"]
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
        f.write("# Proposed filing rules. Format:  from:<address or domain> => <label>    # tier, unfiled messages it covers\n")
        f.write("# Tier A = learned from your existing labels. Tier B = heuristic (bulk/automated/personal). Edit or delete freely.\n")
        f.write(f"# NEW labels that will be created: {L_RECEIPT} ; {L_NOTIF}\n")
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
        w.writerow(["label", "messages", "distinct_senders"])
        for k, v in sorted(label_senders.items(), key=lambda kv: -len(kv[1])):
            w.writerow([k, len(v), len(set(v))])

    pct = lambda x: f"{100 * x / unfiled:.1f}%"
    lines = [
        f"All Mail: {tot['all']} messages; from you: {tot['mine']}; already filed: {tot['filed']}; unfiled: {tot['unfiled']} "
        f"(of which still in Inbox: {tot['inbox_unfiled']}).",
        f"Rules: {len(final_dom)} domain + {len(final_addr)} address rules.",
        f"Unfiled mail covered by tier A (learned):    {covA:7} ({pct(covA)})",
        f"Unfiled mail covered by tier B (heuristic):  {covB:7} ({pct(covB)})",
        f"Covered automatically (A+B):                 {covA + covB:7} ({pct(covA + covB)})",
        f"Needs your decision to reach {int(a.target * 100)}%: {len(needed)} senders = {covC} more messages -> would total {pct(covA + covB + covC)}",
        f"Long tail left unfiled (not worth a rule):   {tail:7} ({pct(tail)})",
        "New labels the filing step will create: " + "; ".join(sorted(NEW_LABELS)),
    ]
    with open(P("coverage_report.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    print("\n" + "\n".join(lines))
    print(f"\nFiles in {a.out}: filing_rules.txt, needs_decision.csv, filing_rules_review.csv, coverage_report.txt, label_summary.csv.")
    print("Nothing was changed in Gmail.")


if __name__ == "__main__":
    main()
