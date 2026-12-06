#!/usr/bin/env python3
"""list_comcast_domains.py - READ-ONLY. Every unique sender domain currently in Comcast (all folders except Trash/Junk/Drafts/Sent)
-> {NIGHTLY}\archive_analysis\comcast_domains_to_mark.csv  (type TRASH in the 'folder' column to mark one)."""
import csv, email, os, sys
ONLY = sys.argv[1] if len(sys.argv) > 1 else None   # e.g. INBOX
from collections import Counter, defaultdict
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cleanup_paths import COMCAST_FILING, NIGHTLY
import nightly_setup as ns, nightly_inbox_cleanup as nc, analyze_archives as aa
import archive_comcast_to_gmail as ac
import build_label_rules as bl
sec = ns.load_secrets()
os.environ["COMCAST_PW"] = sec["comcast"]
im = ac.connect(ac.COMCAST_HOST, nc.COMCAST_USER, "Comcast", False)
folders = sorted({s if isinstance(s, str) else s[0] for s in ac.list_folders(im)})
trash = nc.load_trash(str(COMCAST_FILING / "trash_domains.txt"))
cnt, fol, subj, addrs, last = Counter(), defaultdict(Counter), {}, defaultdict(Counter), {}
for f in folders:
    if f in ("Trash", "Junk", "Drafts", "Sent") or (ONLY and f != ONLY):
        continue
    im = ac.live(im)
    typ, _ = im.select(ac.q(f), readonly=True)
    if typ != "OK":
        continue
    typ, d = im.uid("SEARCH", None, "ALL")
    uids = d[0].split() if typ == "OK" and d and d[0] else []
    print(f"{f}: {len(uids)}", flush=True)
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
                dom = ad.split("@")[-1]
                cnt[dom] += 1; fol[dom][f.split("/")[-1]] += 1; addrs[dom][ad] += 1
                subj.setdefault(dom, aa.dh(m.get("Subject"))[:60])
out = os.path.join(str(NIGHTLY), "archive_analysis", "comcast_inbox_domains_to_mark.csv" if ONLY else "comcast_domains_to_mark.csv")
with open(out, "w", newline="", encoding="utf-8-sig") as fh:
    w = csv.writer(fh)
    w.writerow(["domain", "messages", "addresses", "main_folders", "sample_subject", "folder"])
    for dom, n in cnt.most_common():
        flag = "" if dom not in bl.PUBLIC else "  (webmail: people - mark TRASH only if you mean every sender)"
        w.writerow([dom, n, len(addrs[dom]), "; ".join(f"{k} {v}" for k, v in fol[dom].most_common(2)), subj[dom] + flag, "TRASH" if dom in trash else ""])
print(len(cnt), "domains,", sum(cnt.values()), "messages ->", out)
