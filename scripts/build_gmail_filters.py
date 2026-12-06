#!/usr/bin/env python3
"""
build_gmail_filters.py - turns your filing rules into a Gmail filters file, so NEW mail files itself the way
gmail_file_mail.py filed the old mail. OFFLINE: it reads local files and writes one XML file. It never connects to Gmail;
you import the file yourself (Gmail > Settings > See all settings > Filters and Blocked Addresses > Import filters).

Inputs: filing_rules.txt (tier A/B rules), decisions CSV (rows YOU labelled win; rows prefilled=auto are suggestions),
        optional --remap FROM=>TO (same meaning as in gmail_file_mail.py).
Rules to a label with sub-labels go to Parent/General. DELETE and SKIP rows, and non-taxonomy labels, are left out.

How each label behaves (edit POLICY below to change):
  Promos, News & Substack ......... label, skip the Inbox, mark read
  Job Feeds ....................... label, skip the Inbox, mark read, never spam
  Notifications ................... label, skip the Inbox (stays unread so you notice real alerts)
  Receipts & Statements ........... label only (stays in the Inbox), never spam
  everything else (clients, volunteer, personal, ...) ... label only, never spam
Every filter applies ONE leaf label. Where a more specific rule (an address, or a sub-domain) points to a different label than
its domain, the domain's filter excludes it (-from:) so a message never gets two labels.

Gmail limits: about 1,000 filters and about 1,500 characters per search; senders are grouped into several filters per
label to stay well inside both.

  python build_gmail_filters.py --rules {GMAIL_FILING}\\filing_rules.txt --decisions {GMAIL_FILING}\\decisions_combined.csv ^
      --out {GMAIL_FILING}\\gmail_filters_from_rules.xml
Options: --min-count 3 (ignore auto-learned address rules with fewer messages)  --remap FROM=>TO  --max-chars 1200
"""
import argparse
import csv
import os
import re
import sys
from collections import defaultdict
from xml.sax.saxutils import quoteattr

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import gmail_file_mail as g

NOTIF = "9-Archive & System/3-Newsletters & Notifications"
POLICY = {
    NOTIF + "/Promos": dict(archive=True, read=True, spam=False),
    NOTIF + "/News & Substack": dict(archive=True, read=True, spam=False),
    "6-Job Search/Job Feeds": dict(archive=True, read=True, spam=True),
    NOTIF + "/Notifications": dict(archive=True, read=False, spam=False),
    NOTIF + "/Receipts & Statements": dict(archive=False, read=False, spam=True),
}
DEFAULT_POLICY = dict(archive=False, read=False, spam=True)


def read_rules(path, min_count):
    """Return {key: (label, count)} for filing_rules.txt lines; count from the '# A, N msgs' comment (None if absent)."""
    out = {}
    with open(path, encoding="utf-8") as f:
        for line in f:
            body, _, comment = line.partition("#")
            body = body.strip()
            if not body.startswith("from:") or "=>" not in body:
                continue
            key, label = (x.strip() for x in body[5:].split("=>", 1))
            m = re.search(r"(\d+) msgs", comment)
            n = int(m.group(1)) if m else None
            if "@" in key and n is not None and n < min_count:
                continue   # one-off sender: not worth a filter
            out[key.lower()] = (label, n)
    return out


def final_labels(rules, decisions_path, remaps):
    """Merge rules + decisions (your rows win), then apply remaps and the General rule. Returns {key: label}."""
    merged = {k: v[0] for k, v in rules.items()}
    if decisions_path:
        with open(decisions_path, encoding="utf-8-sig", newline="") as f:
            for r in csv.DictReader(f):
                label = (r.get("label") or "").strip()
                key = (r.get("domain_or_address") or r.get("sender") or "").strip().lower()
                if not label or not key or key.startswith("(no address") or "." not in key and "@" not in key:
                    continue
                auto = (r.get("prefilled") or "").strip().lower() == "auto"
                if auto and key in merged:
                    continue    # a learned rule is more precise than an auto-prefilled domain guess
                merged[key] = label
    all_labels = set(merged.values())
    result = {}
    for k, lab in merged.items():
        lab = remaps.get(lab, lab)
        if lab.strip().upper() in ("DELETE", "SKIP", "TRASH", "IGNORE"):
            continue
        if lab.startswith("9-Archive & System/5-Legacy Archives"):
            continue    # legacy archives are history: new mail never files there
        if g.label_leaf_problem(lab, set()) and "sub-labels" not in (g.label_leaf_problem(lab, set()) or ""):
            continue    # outside the taxonomy / not a real category
        result[k] = lab
    # a label that has sub-labels among the targets (or is a known parent) files under General
    parents = {p for lab in set(result.values()) for p in [lab.rsplit("/", 1)[0]] if "/" in lab}
    parents |= {"6-Job Search", "5-Personal", "9-Archive & System/5-Legacy Archives/Comcast Mail (legacy)"}
    for k, lab in list(result.items()):
        if lab in parents:
            result[k] = lab + "/General"
    return result


def specificity(key):
    return (2, 0) if "@" in key else (1, key.count("."))


def build_groups(final, max_chars):
    """Return list of (label, senders(list), exclusions(list)). One-leaf-label-per-message via -from exclusions."""
    keys = sorted(final)
    excl = defaultdict(list)
    for k in keys:
        if "@" in k:
            continue
        for o in keys:
            if o == k or final[o] == final[k]:
                continue
            more_specific = (o.endswith("@" + k) or o.endswith("." + k) if "@" not in o else
                             (o.split("@")[-1] == k or o.split("@")[-1].endswith("." + k)))
            if "@" not in o:
                more_specific = o.endswith("." + k)
            if more_specific:
                excl[k].append(o)
    groups = []
    by_label = defaultdict(list)
    for k in keys:
        if excl[k]:
            groups.append((final[k], [k], sorted(excl[k])))
        else:
            by_label[final[k]].append(k)
    for label, ks in by_label.items():
        cur, size = [], 0
        for k in sorted(ks):
            if cur and size + len(k) + 4 > max_chars:
                groups.append((label, cur, []))
                cur, size = [], 0
            cur.append(k)
            size += len(k) + 4
        if cur:
            groups.append((label, cur, []))
    return groups


def to_xml(groups):
    lines = ["<?xml version='1.0' encoding='UTF-8'?>",
             "<feed xmlns='http://www.w3.org/2005/Atom' xmlns:apps='http://schemas.google.com/apps/2006'>",
             "\t<title>Mail Filters</title>"]
    for label, senders, exc in groups:
        pol = POLICY.get(label, DEFAULT_POLICY)
        lines += ["\t<entry>", "\t\t<category term='filter'></category>", "\t\t<title>Mail Filter</title>", "\t\t<content></content>",
                  f"\t\t<apps:property name='from' value={quoteattr(' OR '.join(senders))}/>"]
        if exc:
            lines.append(f"\t\t<apps:property name='hasTheWord' value={quoteattr('-from:(' + ' OR '.join(exc) + ')')}/>")
        lines.append(f"\t\t<apps:property name='label' value={quoteattr(label)}/>")
        if pol["archive"]:
            lines.append("\t\t<apps:property name='shouldArchive' value='true'/>")
        if pol["read"]:
            lines.append("\t\t<apps:property name='shouldMarkAsRead' value='true'/>")
        if pol["spam"]:
            lines.append("\t\t<apps:property name='shouldNeverSpam' value='true'/>")
        lines.append("\t</entry>")
    lines.append("</feed>")
    return "\n".join(lines) + "\n"


def main():
    ap = argparse.ArgumentParser(description="Offline: build a Gmail filters XML from the filing rules.")
    ap.add_argument("--rules", required=True)
    ap.add_argument("--decisions")
    ap.add_argument("--out", required=True)
    ap.add_argument("--min-count", type=int, default=3)
    ap.add_argument("--max-chars", type=int, default=1200)
    ap.add_argument("--remap", action="append", metavar="FROM=>TO")
    a = ap.parse_args()
    remaps = {}
    for spec in a.remap or []:
        s, _, d = spec.partition("=>")
        if s.strip() and d.strip():
            remaps[s.strip()] = d.strip()
    rules = read_rules(a.rules, a.min_count)
    final = final_labels(rules, a.decisions, remaps)
    groups = build_groups(final, a.max_chars)
    xml = to_xml(groups)
    try:
        open(a.out, "a").close()
    except PermissionError:
        a.out = a.out.replace(".xml", "_new.xml")
        print(f"(output file is locked; writing {a.out} instead)")
    with open(a.out, "w", encoding="utf-8", newline="\n") as f:
        f.write(xml)
    review = os.path.join(os.path.dirname(os.path.abspath(a.out)), "REVIEW_ONLY_filter_senders_list.csv")   # not importable
    with open(review, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["sender_or_domain", "label", "behavior", "excludes_more_specific"])
        for label, senders, exc in sorted(groups, key=lambda x: (x[0], x[1])):
            pol = POLICY.get(label, DEFAULT_POLICY)
            how = ("archive+mark read" if pol["archive"] and pol["read"] else "archive" if pol["archive"] else "stays in Inbox")
            for s in senders:
                w.writerow([s, label, how, " ".join(exc)])
    print(f"Every sender with its label and behavior, for review: {review}")
    per = defaultdict(lambda: [0, 0])
    for label, senders, exc in groups:
        per[label][0] += 1
        per[label][1] += len(senders)
    print(f"{len(final)} sender/domain rules -> {len(groups)} filters (Gmail allows about 1,000). Written to {a.out}")
    for label, (nf, ns) in sorted(per.items(), key=lambda kv: -kv[1][1]):
        pol = POLICY.get(label, DEFAULT_POLICY)
        how = ("archive+read" if pol["archive"] and pol["read"] else "archive" if pol["archive"] else "stays in Inbox")
        print(f"  {nf:3} filters  {ns:5} senders  {label}  [{how}]")
    print("\nImport: Gmail > Settings > See all settings > Filters and Blocked Addresses > Import filters > choose the file.")
    print("Filters apply to NEW mail only (the old mail is already filed). Review the list before ticking 'Create filters'.")


if __name__ == "__main__":
    main()
