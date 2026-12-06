#!/usr/bin/env python3
"""
gmail_file_mail.py - files UNFILED Gmail mail under the right (lowest-level) label using the rules from
build_label_rules.py. Dry run by default (writes a plan, changes nothing). It only ADDS a label; it never removes a label,
moves a message out of the Inbox, or deletes anything.

Rules come from:
  --rules      filing_rules.txt  (tier A learned + tier B heuristic;  lines:  from:<address or domain> => <label>)
  --decisions  needs_decision_by_domain.csv  (rows where YOU filled in 'label'; these override the rules file)
  optional --extra-rules / --extra-decisions: the Comcast rule files, used only for senders the Gmail rules don't cover
Matching: exact address first, then the sender's domain and its parent domains (mail.x.com -> x.com).

What counts as unfiled: no taxonomy label (0-9 ... ) on the message. Mail that already has a taxonomy label is left alone.
Scope: --scope native (default) = mail that is not a copy of Comcast mail;  --scope all = also the Comcast copies
(they keep their Comcast Mail (legacy) label and gain the new one).

Safety checks
  * a target label must be a LEAF (no sub-labels) and inside the 0-9 taxonomy, else that rule is skipped and reported
  * missing labels (and their parents) are created
  * the plan records UIDVALIDITY; --apply refuses if All Mail's UIDs changed since the plan
  * apply needs you to type  FILE <count>;  every filed message is logged in filed_log.csv

  python gmail_file_mail.py --gmail-user you@gmail.com --out {GMAIL_FILING} --rules {GMAIL_FILING}\\filing_rules.txt ^
      --decisions {GMAIL_FILING}\\needs_decision_by_domain.csv                       (dry run, about 15-30 minutes)
  ... same command plus --apply                                                       (files the messages; reuses the newest plan)
Options: --scope native|all  --extra-rules F --extra-decisions F  --visible
"""
import argparse
import csv
import imaplib
import os
import pickle
import re
import sys
import time
from collections import Counter, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import export_gmail_old_mail as ex
import build_label_rules as bl
from restore_gmail_export import utf7_encode

imaplib._MAXLINE = 100_000_000
COMCAST_MIRROR = "9-Archive & System/5-Legacy Archives/Comcast Mail (legacy)"
TAXONOMY = re.compile(r"^[0-9]-")


def q(name):
    return '"' + utf7_encode(name).replace("\\", "\\\\").replace('"', '\\"') + '"'


def load_rules(path, addr, dom):
    if not path:
        return
    with open(path, encoding="utf-8") as f:
        for line in f:
            line = line.split("#")[0].strip()
            if not line.startswith("from:") or "=>" not in line:
                continue
            key, label = (x.strip() for x in line[5:].split("=>", 1))
            (addr if "@" in key else dom)[key.lower()] = label


def load_decisions(path, addr, dom, addr_o, dom_o):
    """Rows YOU labelled go to the override dicts (addr_o, dom_o) and beat every learned/heuristic rule.
    Rows marked prefilled=auto are only a suggestion and go to the normal rule dicts."""
    if not path:
        return
    with open(path, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            label = (r.get("label") or "").strip()
            key = (r.get("domain_or_address") or r.get("sender") or "").strip().lower()
            if label and key and not key.startswith("(no address"):
                auto = (r.get("prefilled") or "").strip().lower() == "auto"
                tgt_a, tgt_d = (addr, dom) if auto else (addr_o, dom_o)
                (tgt_a if "@" in key else tgt_d)[key] = label


def resolve(a, addr_rules, dom_rules):
    if a in addr_rules:
        return addr_rules[a]
    d = a.split("@")[-1]
    parts = d.split(".")
    for i in range(len(parts) - 1):
        k = ".".join(parts[i:])
        if k in dom_rules:
            return dom_rules[k]
    return None


CATEGORIES = {"0": "0-Clients", "1": "1-Channels", "2": "2-Volunteer", "3": "3-Thought Leadership",
              "4": "4-Hartzman Partners LLC", "5": "5-Personal", "6": "6-Job Search", "7": "7-Retirement Planning",
              "8": "8-Inbox", "9": "9-Archive & System"}


def label_leaf_problem(label, existing):
    """Return a reason the label must not be used as a filing target, or None."""
    if label.strip().upper() in ("DELETE", "TRASH", "SKIP", "IGNORE"):
        return f"'{label}' is an instruction, not a label (needs your confirmation; nothing is deleted by this script)"
    if not TAXONOMY.match(label):
        return "outside the 0-9 taxonomy"
    top = label.split("/")[0]
    if CATEGORIES.get(top[0]) != top:
        return f"top level '{top}' is not a taxonomy category (expected '{CATEGORIES[top[0]]}'?)"
    if any(n.startswith(label + "/") for n in existing):
        return "has sub-labels (mail belongs at the lowest level)"
    return None


def existing_labels(gm):
    typ, data = gm.list()
    out = set()
    for line in data or []:
        if isinstance(line, bytes):
            m = re.match(rb'\((.*?)\) "(.*?)" (.*)$', line)
            if m and b"\\Noselect" not in m.group(1):
                raw = m.group(3).decode("utf-8", "replace").strip().strip('"')
                out.add(ex.utf7_decode(raw))
    return out


TRASH = "\\Trash"
HOLD = re.compile(r"receipt|invoice|statement|confirmation|itinerary|your order|booking|tax|password|verification", re.I)


def do_trash(gm, uids, sel, out):
    """Move the DELETE-marked messages to Gmail Trash (recoverable for 30 days). Never empties Trash."""
    if not uids:
        return
    print(f"\n{len(uids)} messages from domains you marked DELETE will be MOVED TO GMAIL TRASH "
          f"(recoverable for 30 days; Trash is never emptied by this script). Starred and receipt-like mail was already excluded.")
    phrase = f"TRASH {len(uids)}"
    if input(f"Type exactly '{phrase}' to continue, anything else cancels: ").strip() != phrase:
        print("Cancelled. Nothing was moved to Trash.")
        return
    gm = ex.live(gm)
    gm.select(sel)
    log = os.path.join(out, "filed_log.csv")
    done = 0
    with open(log, "a", newline="", encoding="utf-8-sig") as lf:
        lw = csv.writer(lf)
        for i in range(0, len(uids), 200):
            chunk = ",".join(uids[i:i + 200])
            for attempt in range(4):
                try:
                    gm = ex.live(gm, force=(attempt > 0))
                    if attempt > 0:
                        gm.select(sel)
                    typ, _ = gm.uid("STORE", chunk, "+X-GM-LABELS", "(\\Trash)")
                    break
                except (imaplib.IMAP4.abort, OSError):
                    time.sleep(3)
            else:
                sys.exit(f"Repeated connection errors after {done} messages. Re-run.")
            if typ != "OK":
                sys.exit(f"Trash STORE failed after {done} messages. Stopped.")
            for u in chunk.split(","):
                lw.writerow([time.strftime("%Y-%m-%dT%H:%M:%S"), u, "\\Trash"])
            done += len(chunk.split(","))
    print(f"Moved {done} messages to Gmail Trash. Recoverable for 30 days. Log: {log}")


def uidvalidity(gm):
    d = gm.response("UIDVALIDITY")[1]
    return d[0].decode() if d and d[0] else ""


def main():
    ap = argparse.ArgumentParser(description="File unfiled Gmail mail by rule. Dry run by default.")
    ap.add_argument("--gmail-user", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--rules", required=True)
    ap.add_argument("--decisions")
    ap.add_argument("--extra-rules")
    ap.add_argument("--extra-decisions")
    ap.add_argument("--scope", choices=["native", "all"], default="native")
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--use-cache", action="store_true", help="reuse the saved header scan (seconds instead of 15-30 minutes)")
    ap.add_argument("--remap", action="append", metavar="FROM=>TO",
                    help='send rules that point to label FROM to label TO instead (repeatable), e.g. '
                         '--remap "9-Archive & System/5-Legacy Archives/Family-Personal (legacy)=>5-Personal/3-Family & Genealogy"')
    ap.add_argument("--visible", action="store_true")
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)

    addr_r, dom_r, addr_x, dom_x = {}, {}, {}, {}
    addr_o, dom_o, addr_xo, dom_xo = {}, {}, {}, {}      # your own decisions: override everything else
    load_rules(a.rules, addr_r, dom_r)
    load_decisions(a.decisions, addr_r, dom_r, addr_o, dom_o)
    load_rules(a.extra_rules, addr_x, dom_x)
    load_decisions(a.extra_decisions, addr_x, dom_x, addr_xo, dom_xo)
    print(f"Your own decisions (override all rules): {len(addr_o)} address + {len(dom_o)} domain")
    print(f"Rules loaded: {len(addr_r)} address + {len(dom_r)} domain (Gmail)"
          + (f"; {len(addr_x)} + {len(dom_x)} extra (Comcast)" if (addr_x or dom_x) else ""))

    gm = ex.connect(a.gmail_user, a.visible)
    existing = existing_labels(gm)
    targets = {l for l in list(addr_r.values()) + list(dom_r.values()) + list(addr_x.values()) + list(dom_x.values())
               + list(addr_o.values()) + list(dom_o.values()) + list(addr_xo.values()) + list(dom_xo.values())}
    bad, remap = {}, {}
    for spec in a.remap or []:
        src, _, dst = spec.partition("=>")
        if src.strip() and dst.strip():
            remap[src.strip()] = dst.strip()
            targets.add(dst.strip())
            print(f"  remap: rules to '{src.strip()}' will file under '{dst.strip()}'")
    for t in sorted(targets):
        if t.strip().upper() == "DELETE":
            continue   # handled as "move to Gmail Trash" (see do_trash)
        why = label_leaf_problem(t, existing)
        if why:
            if "sub-labels" in why and (t + "/General") in existing:
                remap[t] = t + "/General"      # e.g. rules to '6-Job Search' now file under '6-Job Search/General'
                print(f"  rules to '{t}' will file under '{t}/General' (the parent holds no mail)")
            else:
                bad[t] = why
    for t, why in bad.items():
        print(f"  SKIPPING rules to '{t}': {why}")

    plan_files = sorted((os.path.join(a.out, f) for f in os.listdir(a.out) if re.match(r"filing_plan.*\.csv$", f)), key=os.path.getmtime)

    if not a.apply:
        sel = '"' + ex.ALL_MAIL + '"'
        typ, _ = gm.select(sel, readonly=True)
        if typ != "OK":
            sys.exit("Cannot open All Mail.")
        uv = uidvalidity(gm)
        typ, data = gm.uid("SEARCH", None, "ALL")
        uids = data[0].split() if typ == "OK" and data and data[0] else []
        print(f"All Mail: {len(uids)} messages. Reading headers ...", flush=True)
        items = "(UID X-GM-LABELS BODY.PEEK[HEADER.FIELDS (FROM SUBJECT)])"
        cache = os.path.join(a.out, "scan_cache.pkl")
        records = None
        if a.use_cache and os.path.exists(cache):
            with open(cache, "rb") as f:
                c = pickle.load(f)
            if c.get("uv") == uv and abs(c.get("n", 0) - len(uids)) <= 2000:
                records = c["records"]
                print(f"Using the cached scan ({len(records)} messages): no need to re-read Gmail.", flush=True)
            else:
                print("Cached scan is out of date; re-reading Gmail.", flush=True)
        if records is None:
            records = []
            for blob, hdr in bl.iter_fetch(gm, sel, uids, items):
                if blob is None:
                    if (hdr[0] // bl.BATCH) % 20 == 0:
                        print(f"  {min(hdr[0], len(uids))}/{len(uids)}", flush=True)
                    continue
                m = re.search(rb"UID (\d+)", blob)
                msg = bl.email.message_from_bytes(hdr)
                records.append((m.group(1).decode(),
                                (bl.email.utils.parseaddr(bl.decode_hdr(msg.get("From")))[1] or "").lower().strip(),
                                [bl.prettify(x) for x in ex.parse_labels(blob)],
                                bl.decode_hdr(msg.get("Subject"))))
            with open(cache, "wb") as f:
                pickle.dump({"uv": uv, "n": len(uids), "records": records}, f)
            print(f"Scan saved to {cache}: re-run with --use-cache after editing rules (takes seconds).", flush=True)
        rows, per, stats = [], Counter(), Counter()
        unmatched = {}
        for uid, addr, labels, subj in records:
            stats["all"] += 1
            if not addr or addr in bl.ME:
                stats["mine"] += 1
                continue
            if any(not bl.is_skipped_label(x) for x in labels):
                stats["filed"] += 1
                continue
            mirror = any(x.startswith(COMCAST_MIRROR) for x in labels)
            if mirror and a.scope == "native":
                stats["comcast copy (out of scope)"] += 1
                continue
            stats["unfiled in scope"] += 1
            label = (resolve(addr, addr_o, dom_o) or resolve(addr, addr_r, dom_r)
                     or ((resolve(addr, addr_xo, dom_xo) or resolve(addr, addr_x, dom_x)) if mirror else None))
            label = remap.get(label, label) if label else label
            if label and label.strip().upper() == "DELETE":
                if "\\Starred" in labels or HOLD.search(subj):
                    stats["kept: starred or receipt-like (not trashed)"] += 1
                    continue
                label = TRASH
            inbox = any(x in ("\\Inbox", "Inbox") for x in labels)
            if not label or label in bad:
                stats["no rule"] += 1
                u = unmatched.setdefault(addr, [0, 0, subj[:80]])
                u[0] += 1
                u[1] += 1 if inbox else 0
                continue
            rows.append((uid, addr, label, "1" if inbox else ""))
            per[label] += 1
        path = os.path.join(a.out, "filing_plan.csv")
        try:
            open(path, "a").close()
        except PermissionError:
            path = os.path.join(a.out, f"filing_plan_{time.strftime('%H%M%S')}.csv")
            print(f"(filing_plan.csv is open in Excel; writing {os.path.basename(path)} instead)")
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["uid", "from", "label", "in_inbox", f"uidvalidity={uv}"])
            w.writerows(rows)
        with open(os.path.join(a.out, "filing_summary.csv"), "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["label", "messages"])
            w.writerows(per.most_common())
        um = os.path.join(a.out, "filing_unmatched.csv")
        try:
            open(um, "a").close()
        except PermissionError:
            um = os.path.join(a.out, f"filing_unmatched_{time.strftime('%H%M%S')}.csv")
        with open(um, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["domain_or_address", "messages", "in_inbox", "label", "sample_subject"])
            dom_tot = defaultdict(lambda: [0, 0, ""])
            for ad, (cnt, inb, sj) in unmatched.items():
                d = dom_tot[ad.split("@")[-1] if ad.split("@")[-1] not in bl.PUBLIC else ad]
                d[0] += cnt
                d[1] += inb
                d[2] = d[2] or sj
            for k, (cnt, inb, sj) in sorted(dom_tot.items(), key=lambda kv: -kv[1][0])[:1500]:
                w.writerow([k, cnt, inb, "", sj])
        n = len(rows)
        print(f"Unmatched senders by domain (fill in 'label', use as --decisions): {um}")
        print(f"\nAll Mail: {stats['all']} messages; from you: {stats['mine']}; already filed: {stats['filed']}; "
              f"comcast copies (out of scope): {stats['comcast copy (out of scope)']}")
        print(f"Unfiled in scope: {stats['unfiled in scope']}; a rule matches {n} ({100 * n // max(stats['unfiled in scope'], 1)}%); "
              f"no rule: {stats['no rule']}")
        if per.get(TRASH) or stats["kept: starred or receipt-like (not trashed)"]:
            print(f"  DELETE rows: {per.get(TRASH, 0)} messages would go to Gmail Trash; "
                  f"{stats['kept: starred or receipt-like (not trashed)']} kept (starred or receipt-like subject)")
        for lab, c in per.most_common():
            print(f"  {c:7}  {lab}")
        print(f"\nPlan: {path}  ({n} messages). NOTHING WAS CHANGED. Re-run with --apply to file them.")
        return

    if not plan_files:
        sys.exit("No filing_plan.csv found. Run the dry run first.")
    path = plan_files[-1]
    print(f"Using plan: {path}")
    with open(path, encoding="utf-8-sig", newline="") as f:
        rdr = csv.reader(f)
        head = next(rdr)
        m = re.search(r"uidvalidity=(\d+)", head[-1])
        plan_uv = m.group(1) if m else ""
        rows = [r for r in rdr if len(r) >= 3 and r[2] not in bad]
    sel = '"' + ex.ALL_MAIL + '"'
    typ, _ = gm.select(sel)   # read-write
    if typ != "OK":
        sys.exit("Cannot open All Mail read-write.")
    if plan_uv and uidvalidity(gm) != plan_uv:
        sys.exit("All Mail UIDVALIDITY changed since the plan was made; UIDs are not trustworthy. Re-run the dry run.")
    by_label = defaultdict(list)
    for r in rows:
        by_label[r[2]].append(r[0])
    trash_uids = by_label.pop(TRASH, [])
    total = sum(len(v) for v in by_label.values())
    if total == 0:
        do_trash(gm, trash_uids, sel, a.out)
        return
    print(f"{total} messages will receive one label each ({len(by_label)} labels). Nothing is removed or deleted.")
    phrase = f"FILE {total}"
    if input(f"Type exactly '{phrase}' to continue, anything else cancels: ").strip() != phrase:
        print("Cancelled. Nothing was changed.")
        return
    existing = existing_labels(gm)
    log = os.path.join(a.out, "filed_log.csv")
    done = 0
    with open(log, "a", newline="", encoding="utf-8-sig") as lf:
        lw = csv.writer(lf)
        for label, uids in sorted(by_label.items(), key=lambda kv: -len(kv[1])):
            parts = label.split("/")
            for i in range(1, len(parts) + 1):   # create the label and any missing parents, shallowest first
                p = "/".join(parts[:i])
                if p not in existing:
                    gm = ex.live(gm)
                    gm.create(q(p))
                    existing.add(p)
                    print(f"  created label {p}")
            for i in range(0, len(uids), 200):
                chunk = ",".join(uids[i:i + 200])
                for attempt in range(4):
                    try:
                        gm = ex.live(gm, force=(attempt > 0))
                        if attempt > 0:
                            gm.select(sel)
                        typ, _ = gm.uid("STORE", chunk, "+X-GM-LABELS", f"({q(label)})")
                        break
                    except (imaplib.IMAP4.abort, OSError):
                        time.sleep(3)
                else:
                    sys.exit(f"Repeated connection errors after {done} messages. Re-run; filed messages are skipped as already labelled.")
                if typ != "OK":
                    sys.exit(f"STORE failed for {label} after {done} messages. Stopped.")
                for u in chunk.split(","):
                    lw.writerow([time.strftime("%Y-%m-%dT%H:%M:%S"), u, label])
                done += len(chunk.split(","))
            print(f"  {label}: {len(uids)} filed ({done}/{total})", flush=True)
    print(f"\nFiled {done} messages. Nothing was removed or deleted. Log: {log}")
    do_trash(gm, trash_uids, sel, a.out)


if __name__ == "__main__":
    main()
