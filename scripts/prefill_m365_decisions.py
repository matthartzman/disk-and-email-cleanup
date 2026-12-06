#!/usr/bin/env python3
"""
prefill_m365_decisions.py - fills the 'folder' column of m365_needs_decision.csv for the OBVIOUS domains, and writes
suggestions for folders that do not exist yet into a 'proposal' column. Offline: it only edits the CSV (a .bak is kept).

  python prefill_m365_decisions.py {M365_FILING}\\m365_needs_decision.csv                      (prefill + proposals)
  python prefill_m365_decisions.py {M365_FILING}\\m365_needs_decision.csv --approve-proposals   (also copy proposals into 'folder')

Rows it fills carry 'auto' in a 'prefilled' column; rows you filled by hand are never changed.
Folders named in 'proposal' do not exist yet: apply them with m365_file_mail.py --create-missing.
"""
import csv
import re
import shutil
import sys

import m365_file_mail as m
import prefill_decisions as pd

CH = "1-Channels/"
EXISTING = [
    (r"globaladvisoryalliance", CH + "Global Advisory Alliance"), (r"itally", CH + "IT Ally"), (r"truebridge", CH + "TrueBridge"),
    (r"trivista", CH + "TriVista"), (r"metaexperts", CH + "MetaExperts"), (r"blutinuity", CH + "BluTinuity"),
    (r"(^|\.)cap\.org$", "0-Clients/CAP"), (r"hucu\.ai", "0-Clients/hucu.ai"),
    (r"hensleycpas", "4-Hartzman Partners LLC/3-Taxes & Accounting"), (r"thehartford", "4-Hartzman Partners LLC/2-Insurance"),
    (r"theoperators|qwoted", m.F_NEWS),
    # newsletters / event and research marketing that carry no bulk header
    (r"(^|\.)tei\.net$|brighttalk|marketsandmarkets|gminsights|dresnerco|numawayne|(^|\.)onedrive\.com$|beckershealthcare|"
     r"paychex\.com$|businesstalentgroup|specopssoft|similarweb|picussecurity|cloudsecurityalliance|founderscard", m.F_NEWS),
]
CSH = r"clearspringhealthcare|thecsts|mirrahealthcare|group1001|btbassociates|sooromanoff"
PUBLIC = re.compile(r"@(gmail|comcast|icloud|yahoo|outlook|hotmail|aol|me|msn)\.", re.I)


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    path, approve = sys.argv[1], "--approve-proposals" in sys.argv
    shutil.copyfile(path, path + ".bak")
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    fields = list(rows[0].keys())
    for c in ("proposal", "prefilled"):
        if c not in fields:
            fields.append(c)
    filled = proposed = approved = 0
    for r in rows:
        r.setdefault("proposal", "")
        r.setdefault("prefilled", "")
        key = r["domain_or_address"].lower()
        if (r.get("folder") or "").strip() and r["prefilled"] != "auto":
            continue                                   # chosen by you or already filled: leave alone
        folder = ""
        if not PUBLIC.search(key) and not key.startswith("(no address"):
            for rx, f_ in EXISTING:
                if re.search(rx, key):
                    folder = f_
                    break
            if not folder:
                folder = m.LABEL_TO_FOLDER.get(pd.label_for(key), "")
        if folder:
            r["folder"], r["prefilled"] = folder, "auto"
            filled += 1
            continue
        subj = r.get("sample_subjects", "")
        prop = ""
        if re.search(CSH, key):
            prop = "0-Clients/Clear Spring Health"
        elif "trexin" in key:
            prop = "0-Clients/Archive/Trexin - Innovista"
        elif "orion3" in key:
            prop = "1-Channels/Orion3"
        elif "privatedirectors" in key or re.search(r"\bPDA\b", subj):
            prop = "2-Volunteer/PDA"
        if prop:
            r["proposal"] = prop
            proposed += 1
            if approve:
                r["folder"], r["prefilled"] = prop, "auto (approved proposal)"
                approved += 1
    if not any(r["domain_or_address"] == "qwoted.com" for r in rows):
        rows.insert(0, {"domain_or_address": "qwoted.com", "messages": "1039", "senders": "2", "folder": m.F_NEWS, "gmail_hint": "",
                        "example_senders": "notifications", "sample_subjects": "media opportunity newsletters", "proposal": "", "prefilled": "auto"})
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        w.writerows(rows)
    print(f"prefilled {filled} rows; {proposed} rows have a proposal for a new folder; {approved} proposals approved into 'folder'.")


if __name__ == "__main__":
    main()
