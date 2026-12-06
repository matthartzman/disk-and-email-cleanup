#!/usr/bin/env python3
"""
prefill_decisions.py - fills the blank 'label' column of needs_decision_by_domain.csv for the OBVIOUS domains only
(banks/brokerages, travel, retail/sports/entertainment marketing, news, job boards, and the volunteer groups that already
have a Gmail label). Rows it fills get 'auto' in a new 'prefilled' column so you can review or overwrite them.
Real business contacts, personal addresses and anything ambiguous are left blank for you.
Never touches Gmail or Comcast: it only edits the CSV (a .bak copy is kept).

  python prefill_decisions.py {GMAIL_FILING}\\needs_decision_by_domain.csv {COMCAST_FILING}\\needs_decision_by_domain.csv
"""
import csv
import re
import shutil
import sys

NOTIF = "9-Archive & System/3-Newsletters & Notifications"
RECEIPT = NOTIF + "/Receipts & Statements"
NOTIFS = NOTIF + "/Notifications"
PROMO = NOTIF + "/Promos"
NEWS = NOTIF + "/News & Substack"
JOBS = "6-Job Search/Job Feeds"

# (regex on the domain, label). First match wins. Order matters.
RULES = [
    (r"(bankofamerica|chase|citi(bank)?|wellsfargo|usbank|capitalone|americanexpress|amex|discover|synchrony|"
     r"etrade|morganstanley|vanguard|fidelity|schwab|merrill|^ml\.com|transunion|equifax|experian|creditkarma|"
     r"treasurydirect|fiscal\.treasury|irs\.gov|paypal|venmo|intuit|turbotax|quickbooks|gusto|sofi|ally\.com|"
     r"mortgage|proxyvote|broadridge|cointracker|coinbase|geico|statefarm|allstate|progressive|bill\.com|"
     r"southerncompgas|comed|nicor|xfinity|alerts\.comcast|att\.com|verizon|tmobile)", RECEIPT),
    (r"(airbnb|vrbo|marriott|hilton|hyatt|ihg|expedia|booking\.com|tripadvisor|uber|lyft|enterprise\.com|hertz|avis|"
     r"ups\.com|fedex|usps|amazon|apple\.com|ebay|etsy|doordash|grubhub|instacart|opentable|ticketmaster|seatgeek|"
     r"stubhub|eventbrite|zoom\.us|calendly|docusign|dropbox|adventhealth|functionhealth|redfin|zillow|efax)", NOTIFS),
    (r"(southwest|united\.com|delta\.com|aa\.com|jetblue|alaskaair|kayak|travelzoo|groupon|wholefoods|restore\.com|"
     r"miraclesuit|max\.com|hbomax|netflix|spotify|bing\.com|mlbemail|mlb\.com|cubs\.com|nfl|nba|nhl|espn|"
     r"target\.com|walmart|costco|homedepot|lowes|bestbuy|macys|kohls|nordstrom|gap\.com|oldnavy|wayfair|"
     r"alignable|theoperators|touchofmodern|chalktherock|jacuzzi|sephora|ulta|groupon|livingsocial)", PROMO),
    (r"(research\.titan|weforum|techtarget|churchleaders|lww\.com|substack|nytimes|economist|wsj|bloomberg|"
     r"ft\.com|hbr\.org|mckinsey|medium\.com|flipboard|morningbrew|join1440|pitchbook|smartasset|forbes|cnbc|"
     r"axios|theatlantic|newyorker|fastcompany|wired|techcrunch|quora|reddit)", NEWS),
    (r"(candidateops|kimblegroup|jobleads|ladders|indeed|glassdoor|ziprecruiter|monster\.com|execthread|"
     r"boardprospects|simplyhired|careerbuilder|handshake|linkedin)", JOBS),
    (r"(privatedirectors|privatedirectorsassociation)", "2-Volunteer/PDA"),
    (r"(instachart)", "2-Volunteer/Archive/InstaChart (withdrew)"),
    (r"(hucu\.ai)", "2-Volunteer/Hucu.ai"),
]
COMPILED = [(re.compile(p, re.I), lab) for p, lab in RULES]
PUBLIC = re.compile(r"@(gmail|comcast|icloud|yahoo|outlook|hotmail|aol|me|msn|att|sbcglobal|verizon)\.", re.I)


def label_for(key):
    if PUBLIC.search(key) or key.startswith("(no address"):
        return ""
    for rx, lab in COMPILED:
        if rx.search(key):
            return lab
    return ""


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    for path in sys.argv[1:]:
        shutil.copyfile(path, path + ".bak")
        with open(path, encoding="utf-8-sig", newline="") as f:
            rows = list(csv.DictReader(f))
            fields = list(rows[0].keys()) if rows else []
        if "prefilled" not in fields:
            fields.append("prefilled")
        filled = msgs = tot = 0
        by_label = {}
        for r in rows:
            n = int(r["unfiled_messages"] or 0)
            tot += n
            if (r.get("label") or "").strip():
                continue
            lab = label_for(r["domain_or_address"])
            if lab:
                r["label"], r["prefilled"] = lab, "auto"
                filled += 1
                msgs += n
                by_label[lab] = by_label.get(lab, 0) + n
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=fields)
            w.writeheader()
            w.writerows(rows)
        print(f"\n{path}\n  prefilled {filled} of {len(rows)} rows = {msgs} of {tot} decision messages ({100 * msgs // max(tot, 1)}%)")
        for lab, n in sorted(by_label.items(), key=lambda kv: -kv[1]):
            print(f"    {n:6}  {lab}")


if __name__ == "__main__":
    main()
