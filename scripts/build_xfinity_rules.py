#!/usr/bin/env python3
"""
build_xfinity_rules.py - turns the Comcast filing rules into a short table of Xfinity web filters for NEW mail.
OFFLINE: reads local files, writes two files. It never connects to Comcast. You enter the rules yourself in
Xfinity Connect > Settings > Filter Rules (rules run on Comcast's servers, so they work even when Outlook is closed).

Why a short table: entering rules by hand is slow, so it ranks sender text by how much mail it would catch and lists the
top N. Mail from people (no rule) and anything not listed stays in the Inbox.

Inputs
  --rules      {COMCAST_FILING}\\filing_rules.txt                 (tier A/B rules)
  --decisions  {COMCAST_FILING}\\needs_decision_by_domain.csv     (the Comcast decision list; 'label' column)
  --gmail-decisions  {GMAIL_FILING}\\decisions_combined.csv       (optional: rows YOU labelled in Gmail override, where the
                                                                  label maps to a Comcast folder)
  --keep       keep_senders.txt                                   (never filtered)
Labels from the analysis are mapped to your real Comcast folders (FOLDER_MAP below; edit freely). Entries already covered by
your existing four Xfinity rules (and the SPAM-DISCARD rule) are left out.

Outputs (in --out)
  xfinity_filter_table.csv        every candidate: folder, sender-contains text, messages it covers, source, note
  xfinity_filters_by_folder.md    the top N, grouped into ready-to-type rules (rule name, sender-contains list, move-to folder)

  python build_xfinity_rules.py --out {COMCAST_FILING}
Options: --top 80 (entries to put in the typed-in list)   --per-rule 12 (sender texts per rule)
"""
import os as _cp_os
import sys as _cp_sys
_cp_sys.path.insert(0, _cp_os.path.dirname(_cp_os.path.abspath(__file__)))
from cleanup_paths import COMCAST_FILING, GMAIL_FILING, NIGHTLY
import argparse
import csv
import os
import re
from collections import defaultdict

NOTIF = "9-Archive & System/3-Newsletters & Notifications"
FOLDER_MAP = {
    NOTIF + "/Promos": NOTIF,
    NOTIF + "/News & Substack": NOTIF,
    NOTIF + "/Notifications": NOTIF,
    NOTIF + "/Receipts & Statements": "5-Personal/1-Finance & Taxes",
    "6-Job Search/Job Feeds": "1 - Job Search 2024 (1)/Job Feeds",
}
COMCAST_FOLDERS = {   # folders that exist on the server (from comcast_check.py on 2026-11-14)
    NOTIF, "5-Personal/1-Finance & Taxes", "5-Personal/3-Family & Genealogy", "5-Personal/4-Health & Wellness",
    "5-Personal/6-Home & Lifestyle", "5-Personal/6-Home & Lifestyle/Receipts", "1 - Job Search 2024 (1)/Job Feeds",
}
# sender texts your existing Xfinity rules already match ("sender contains"), plus SPAM-DISCARD
EXISTING = ["americanexpress.com", "etrade.com", "bcbsil", "healthequity", "amazon.com", "audible.com", "fourthfrontier",
            "backercity", "seatgeek", "nextdoor", "redfin", "mlbemail.com", "netflix", "kayak", "tonal", "dollarshaveclub",
            "economist.com", "e.1800flowers.com"]
PUBLIC = re.compile(r"@(gmail|comcast|icloud|yahoo|outlook|hotmail|aol|me|msn|att|sbcglobal|verizon|earthlink)\.", re.I)


FINANCE = "5-Personal/1-Finance & Taxes"
FIN = re.compile(r"chase|bankofamerica|bofa|vanguard|schwab|fidelity|etrade|morganstanley|(^|[.@])ml\.com|citi\.com|citibank|"
                 r"americanexpress|discover\.com|capitalone|wellsfargo|transunion|equifax|experian|robinhood|venmo|paypal|"
                 r"intuit|sofi\.|coinbase|proxyvote|treasury|irs\.gov|mortgage|spothero|googleplay|zelle|billpay|"
                 r"comed|nicor|southerncompgas|peoplesgas|ameren|utility|water|electric|insurance|statefarm|allstate|geico", re.I)
SECURITY = re.compile(r"accounts\.google\.com|security|signin|sign-in|password|verif|2fa|otp\.|xfinity|comcast", re.I)   # never filtered
BIG = {"google.com", "apple.com", "amazon.com", "microsoft.com", "linkedin.com", "facebook.com", "facebookmail.com",
       "yahoo.com", "icloud.com", "live.com", "outlook.com"}


def reg_domain(dom):
    """Last two labels of a host name (last three for co.uk-style endings)."""
    p = dom.split(".")
    if len(p) >= 3 and len(p[-1]) == 2 and p[-2] in ("co", "com", "org", "net", "ac", "gov"):
        return ".".join(p[-3:])
    return ".".join(p[-2:]) if len(p) >= 2 else dom


def map_label(label):
    label = (label or "").strip()
    if not label or label.upper() in ("DELETE", "SKIP", "TRASH"):
        return None
    if label in FOLDER_MAP:
        return FOLDER_MAP[label]
    return label if label in COMCAST_FOLDERS else None


def read_rules(path):
    out = {}
    with open(path, encoding="utf-8") as f:
        for line in f:
            body, _, comment = line.partition("#")
            body = body.strip()
            if not body.startswith("from:") or "=>" not in body:
                continue
            key, label = (x.strip() for x in body[5:].split("=>", 1))
            m = re.search(r"(\d+) msgs", comment)
            out[key.lower()] = (label, int(m.group(1)) if m else 1)
    return out


def read_decisions(path, only_user=False):
    out = {}
    if not path or not os.path.exists(path):
        return out
    with open(path, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            label = (r.get("label") or "").strip()
            key = (r.get("domain_or_address") or "").strip().lower()
            if not label or not key or key.startswith("(no address"):
                continue
            if only_user and (r.get("prefilled") or "").strip().lower() == "auto":
                continue
            n = r.get("unfiled_messages") or r.get("total_messages") or "1"
            out[key] = (label, int(n) if str(n).isdigit() else 1)
    return out


def read_keep(path):
    keep = set()
    if path and os.path.exists(path):
        for line in open(path, encoding="utf-8"):
            s = line.split("#")[0].strip().lower()
            if s:
                keep.add(s)
    return keep


def main():
    ap = argparse.ArgumentParser(description="Offline: build an Xfinity filter table from the Comcast rules.")
    ap.add_argument("--out", required=True)
    ap.add_argument("--rules", default=rf"{COMCAST_FILING}\filing_rules.txt")
    ap.add_argument("--decisions", default=rf"{COMCAST_FILING}\needs_decision_by_domain.csv")
    ap.add_argument("--gmail-decisions", default=rf"{GMAIL_FILING}\decisions_combined.csv")
    ap.add_argument("--keep", default=str(NIGHTLY / "keep_senders.txt"))
    ap.add_argument("--top", type=int, default=80)
    ap.add_argument("--per-rule", type=int, default=12)
    a = ap.parse_args()

    merged = {}                                    # key -> (comcast folder, messages, source)
    for k, (lab, n) in read_rules(a.rules).items():
        f = map_label(lab)
        if f:
            merged[k] = (f, n, "rule")
    for k, (lab, n) in read_decisions(a.decisions).items():
        f = map_label(lab)
        if f:
            merged[k] = (f, n, "comcast decision")
        else:
            merged.pop(k, None)
    for k, (lab, n) in read_decisions(a.gmail_decisions, only_user=True).items():
        f = map_label(lab)
        if f:
            merged[k] = (f, n, "your Gmail decision")
    keep = read_keep(a.keep)

    dropped_existing = dropped_keep = dropped_sec = 0
    agg = {}                                       # (folder, sender text) -> [messages, source]
    for k, (f, n, src) in merged.items():
        if k in keep or any(k.endswith(x) or k.endswith("@" + x) for x in keep):
            dropped_keep += 1
            continue
        if any(e in k for e in EXISTING):
            dropped_existing += 1
            continue
        if SECURITY.search(k):
            dropped_sec += 1                       # never hide sign-in / security / verification mail
            continue
        if FIN.search(k):
            f = FINANCE                            # banks, brokerages, payments always go to Finance & Taxes
        text = k
        if "@" in k:
            dom = k.split("@")[-1]
            if not PUBLIC.search("@" + dom + ".") and dom not in BIG:
                text = reg_domain(dom)             # one domain entry covers all of that company's senders
        e = agg.setdefault((f, text), [0, src])
        e[0] += n
    rows = []
    domain_entries = {(f, t) for (f, t) in agg if "@" not in t}
    for (f, t), (n, src) in agg.items():
        if "@" in t:
            parts = t.split("@")[-1].split(".")
            if any((f, ".".join(parts[i:])) in domain_entries for i in range(len(parts) - 1)):
                continue                           # already caught by a domain entry for the same folder
        note = "short text: may match other senders; check" if (len(t) < 8 and "@" not in t) else ""
        rows.append((f, t, n, src, note))
    rows.sort(key=lambda r: -r[2])
    total = sum(r[2] for r in rows) or 1

    os.makedirs(a.out, exist_ok=True)
    with open(os.path.join(a.out, "xfinity_filter_table.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["move_to_folder", "sender_contains", "messages_covered", "source", "note"])
        w.writerows(rows)

    top = rows[:a.top]
    by_folder = defaultdict(list)
    for r in top:
        by_folder[r[0]].append(r)
    lines = ["# Xfinity filters for new mail", "",
             "Enter in Xfinity Connect > Settings > Filter Rules. For each rule: condition **From (sender) contains** any of the",
             "listed texts, action **Move to** the folder. Leave 'mark as read' off. Your existing four rules and SPAM-DISCARD stay as they are.",
             "If a rule only accepts one text at a time, create one rule per text (or lower --per-rule and re-run).", ""]
    covered = 0
    for folder, items in sorted(by_folder.items(), key=lambda kv: -sum(i[2] for i in kv[1])):
        short = folder.split("/")[-1]
        for i in range(0, len(items), a.per_rule):
            chunk = items[i:i + a.per_rule]
            covered += sum(c[2] for c in chunk)
            n = i // a.per_rule + 1
            lines += [f"## Rule: File to {short} ({n})", f"- **Sender contains:** " + ", ".join(c[1] for c in chunk),
                      f"- **Move to:** `{folder}`", f"- covers about {sum(c[2] for c in chunk)} messages of past volume", ""]
        if any(c[4] for c in items):
            lines.append("  Check: " + ", ".join(c[1] for c in items if c[4]) + " are short; confirm they don't match unwanted senders.\n")
    lines.insert(2, f"Top {len(top)} entries cover about {100 * covered // total}% of the mail the rules would catch "
                    f"({covered} of {total} past messages).")
    with open(os.path.join(a.out, "xfinity_filters_by_folder.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")

    print(f"{len(rows)} candidate entries ({dropped_existing} skipped: already covered by your existing Xfinity rules; "
          f"{dropped_keep} skipped: keep-list senders; {dropped_sec} skipped: security/sign-in mail is never filtered).")
    cum = 0
    for i, r in enumerate(rows, 1):
        cum += r[2]
        if i in (10, 25, 50, 80, 100, 150, 200):
            print(f"  top {i:3}: {100 * cum // total}% of the covered mail")
    print(f"\nTyped-in list: top {len(top)} entries in {sum((len(v) + a.per_rule - 1) // a.per_rule for v in by_folder.values())} rules")
    for folder, items in sorted(by_folder.items(), key=lambda kv: -sum(i[2] for i in kv[1])):
        print(f"  {len(items):3} entries  {folder}")
    print(f"\nFiles: {os.path.join(a.out, 'xfinity_filters_by_folder.md')} and xfinity_filter_table.csv")


if __name__ == "__main__":
    main()
