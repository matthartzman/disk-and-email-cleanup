#!/usr/bin/env python3
"""
gmail_label_tidy.py - makes your Gmail label structure consistent. Dry run by default (writes a plan, changes nothing).

CONVENTION (same path in email and OneDrive)
  1. A category's children sit directly under it:           Category/Item
  2. Finished / withdrawn / canceled items live under:      Category/Archive/Item
  3. MAIL LIVES ONLY AT THE LOWEST LABEL. A parent label holds no mail itself: a message carries its most specific label
     only (parent labels are removed from messages that also have a child), and a parent that still holds mail directly
     gets a child named "General" and that mail is moved there.
  4. Depth is at most 3 levels (Category/Archive/Item). Exempt from the depth rule: 9-Archive & System/5-Legacy Archives
     and the "Comcast Mail (legacy)" mirror. The mirror IS included in rule 3 (about 60,000 messages sit on its parent
     label) but its rows need an explicit Y; use --skip-comcast-mirror to leave it out entirely.

ACTIONS it can propose (each has an 'approve' column in label_tidy_plan.csv; only rows with Y are applied)
  CREATE_PARENT  create a missing parent label (e.g. "0-Clients" and "0-Clients/Archive" for "0-Clients/Archive/DivIHN").
                 Gmail only shows a label as nested when its parent label really exists; otherwise the whole path appears
                 as ONE flat label. Creating empty parents fixes this and touches no mail (pre-approved Y).
  CREATE_ARCHIVE every active category gets the same "Archive" sub-label (pre-approved Y; empty label, no mail touched)
  STRIP_PARENT   remove a redundant parent label from messages that also carry a child label (optional, blank by default)
  MOVE_TO_GENERAL  parent holds mail directly -> add Parent/General, then remove Parent from those messages
  RENAME_ARCHIVE   a "(withdrew)/(canceled)/(ended)/(closed)" item outside an Archive level -> Category/Archive/Item
  REPORT_*         findings only (deep labels, empty labels, labels outside the 0-9 taxonomy, name hygiene)
Nothing is ever deleted. Every changed message is logged to tidy_log.csv (message id, label removed, label added) so it can
be reversed. Adding the child label always happens BEFORE the parent label is removed.

  python gmail_label_tidy.py --gmail-user you@gmail.com --out {GMAIL_TIDY}               (dry run: writes label_tidy_plan.csv)
  (edit the approve column: Y to apply, blank to skip)
  python gmail_label_tidy.py --gmail-user you@gmail.com --out {GMAIL_TIDY} --apply
Passwords: prompted (hidden) or GMAIL_PW. Note: renamed labels update Gmail filters automatically, but gmail_cleanup_rules.txt
and the PROTECTED list in gmail_cleanup.py name labels, so update them if a RENAME is applied.
"""
import argparse
import csv
import imaplib
import os
import re
import sys
import time
from collections import defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import export_gmail_old_mail as ex
from restore_gmail_export import utf7_encode

imaplib._MAXLINE = 100_000_000
BATCH = 500
MIRROR = "9-Archive & System/5-Legacy Archives"          # never touched, exempt from depth rule
COMCAST_MIRROR = "9-Archive & System/5-Legacy Archives/Comcast Mail (legacy)"
RESERVED_EMPTY = {"8-Inbox/5-Respond", "8-Inbox/7-Waiting On",
                  "9-Archive & System/3-Newsletters & Notifications/Receipts & Statements",
                  "9-Archive & System/3-Newsletters & Notifications/Notifications"}
FINISHED = re.compile(r"\((withdrew|withdrawn|canceled|cancelled|ended|closed|inactive|completed)\)", re.I)
TAXONOMY = re.compile(r"^[0-9]-")


def q(name):
    return '"' + utf7_encode(name).replace("\\", "\\\\").replace('"', '\\"') + '"'


INCLUDE_MIRROR = True   # set from --skip-comcast-mirror


def touchable(name):
    return name != "INBOX" and not name.startswith("[Gmail]") and (INCLUDE_MIRROR or not name.startswith(COMCAST_MIRROR))


def structural(names, counts):
    """Pure function. names: all user label names; counts: {name: message count}.
    Returns list of findings (action, label, target, note) that need no message-level scan, plus the parents to scan."""
    out = []
    # Gmail only draws "A/B/C" as nested when labels "A" and "A/B" really exist; otherwise it shows one flat label.
    everything = {n for n in names if not n.startswith("[Gmail]")}
    missing = set()
    for n in everything:
        parts = n.split("/")
        for i in range(1, len(parts)):
            anc = "/".join(parts[:i])
            if anc not in everything:
                missing.add(anc)
    for anc in sorted(missing, key=lambda s: (s.count("/"), s)):
        out.append(("CREATE_PARENT", anc, "", "missing parent label; its children show as flat labels in Gmail"))
    cats = {n.split("/")[0] for n in everything if "/" in n and TAXONOMY.match(n) and n.split("/")[0] not in ("8-Inbox", "9-Archive & System")}
    for cat in sorted(cats):
        arch = cat + "/Archive"
        if arch not in everything and arch not in missing:
            out.append(("CREATE_ARCHIVE", arch, "", "every active category gets the same Archive sub-label"))
    names = [n for n in names if touchable(n)]
    nameset = set(names)
    children = defaultdict(list)
    for n in names:
        parts = n.split("/")
        for i in range(1, len(parts)):
            children["/".join(parts[:i])].append(n)
    for n in sorted(names):
        parts = n.split("/")
        legacy = n.startswith(MIRROR)
        if not TAXONOMY.match(parts[0]):
            out.append(("REPORT_OUTSIDE_TAXONOMY", n, "", f"top level '{parts[0]}' is not one of 0-9; {counts.get(n, 0)} messages"))
        if n != n.strip() or "  " in n or "//" in n or any(p != p.strip() for p in parts):
            out.append(("REPORT_NAME_HYGIENE", n, "", "stray spaces or empty path part"))
        if len(parts) > 1 and any(re.match(r"^\d+[a-z]?\s*-\s", p) for p in parts[1:]) and not legacy:
            out.append(("REPORT_NAME_HYGIENE", n, "", "numbered prefix on a sub-item (e.g. '2a - ')"))
        if len(parts) > 3 and not legacy:
            out.append(("REPORT_DEEP", n, "", f"{len(parts)} levels; convention is at most 3"))
        if FINISHED.search(parts[-1]) and "Archive" not in parts[:-1] and not legacy and len(parts) >= 2:
            target = f"{parts[0]}/Archive/{parts[-1]}"
            if target not in nameset:
                out.append(("RENAME_ARCHIVE", n, target, "finished item outside an Archive level"))
        if counts.get(n, 0) == 0 and n not in children and n not in RESERVED_EMPTY and not legacy:
            out.append(("REPORT_EMPTY", n, "", "empty leaf label"))
    parents = sorted(p for p in children if p in nameset and counts.get(p, 0) > 0 and touchable(p))
    return out, parents, children


def list_label_names(gm):
    typ, data = gm.list()
    names = {}
    for line in data or []:
        if not isinstance(line, bytes):
            continue
        m = re.match(rb'\((.*?)\) "(.*?)" (.*)$', line)
        if not m or b"\\Noselect" in m.group(1):
            continue
        raw = m.group(3).decode("utf-8", "replace").strip()
        if raw.startswith('"') and raw.endswith('"'):
            raw = raw[1:-1].replace('\\"', '"').replace("\\\\", "\\")
        names[ex.utf7_decode(raw)] = raw
    return names


def count_of(gm, name):
    typ, data = gm.status(q(name), "(MESSAGES)")
    if typ != "OK" or not data or not data[0]:
        return 0
    m = re.search(rb"MESSAGES (\d+)", data[0])
    return int(m.group(1)) if m else 0


def scan_parent(gm, parent, child_names, rw=False):
    """Return (redundant_uids, direct_only_uids) for messages carrying `parent`."""
    typ, _ = gm.select(q(parent), readonly=not rw)
    if typ != "OK":
        print(f"  cannot open {parent}; skipped")
        return [], []
    typ, data = gm.uid("SEARCH", None, "ALL")
    uids = data[0].split() if typ == "OK" and data and data[0] else []
    kids = set(child_names)
    redundant, direct = [], []
    for i in range(0, len(uids), BATCH):
        chunk = b",".join(uids[i:i + BATCH]).decode()
        res = None
        for attempt in range(4):
            try:
                gm = ex.live(gm, force=(attempt > 0))
                if attempt > 0:
                    gm.select(q(parent), readonly=not rw)
                typ, res = gm.uid("FETCH", chunk, "(UID X-GM-LABELS)")
                if typ == "OK":
                    break
            except (imaplib.IMAP4.abort, OSError):
                time.sleep(3)
        else:
            sys.exit("Repeated connection errors; nothing was changed. Run again.")
        for part in res or []:
            blob = part if isinstance(part, bytes) else (part[0] if isinstance(part, tuple) else b"")
            m = re.search(rb"UID (\d+)", blob)
            if not m:
                continue
            labs = ex.parse_labels(blob)
            (redundant if kids.intersection(labs) else direct).append(m.group(1))
    return redundant, direct


def build(gm):
    names = list_label_names(gm)
    counts = {}
    for n in names:
        if touchable(n):
            counts[n] = count_of(gm, n)
    findings, parents, children = structural(list(names), counts)
    work = []   # (action, label, target, uids, note)
    for p in parents:
        kids = [c for c in children[p] if c != p]
        red, direct = scan_parent(gm, p, kids)
        if red:
            findings.append(("STRIP_PARENT", p, "", f"{len(red)} messages also carry a child label"))
            work.append(("STRIP_PARENT", p, "", red))
        if direct:
            target = p + "/General"
            findings.append(("MOVE_TO_GENERAL", p, target, f"{len(direct)} messages carry only the parent"))
            work.append(("MOVE_TO_GENERAL", p, target, direct))
    return names, counts, findings, work


def main():
    ap = argparse.ArgumentParser(description="Make Gmail labels consistent. Dry run by default.")
    ap.add_argument("--gmail-user", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--skip-comcast-mirror", action="store_true", help="leave the Comcast Mail (legacy) tree alone")
    ap.add_argument("--visible", action="store_true")
    a = ap.parse_args()
    global INCLUDE_MIRROR
    INCLUDE_MIRROR = not a.skip_comcast_mirror
    os.makedirs(a.out, exist_ok=True)
    plan_path = os.path.join(a.out, "label_tidy_plan.csv")

    gm = ex.connect(a.gmail_user, a.visible)
    names, counts, findings, work = build(gm)

    if not a.apply:
        try:
            open(plan_path, "a").close()
        except PermissionError:   # plan is open in Excel: write a new timestamped file instead
            plan_path = os.path.join(a.out, f"label_tidy_plan_{time.strftime('%H%M%S')}.csv")
            print(f"(label_tidy_plan.csv is open in Excel; writing {os.path.basename(plan_path)} instead. Close Excel to avoid this.)")
        with open(plan_path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["action", "label", "target", "messages", "approve", "note"])
            for act, lab, tgt, note in sorted(findings, key=lambda r: (r[0], r[1])):
                n = re.match(r"(\d+) messages", note)
                # label creation and the leaf-only clean-ups are pre-approved; the huge Comcast mirror and renames need an explicit Y
                pre = act in ("CREATE_PARENT", "CREATE_ARCHIVE", "STRIP_PARENT", "MOVE_TO_GENERAL") and not lab.startswith(COMCAST_MIRROR)
                w.writerow([act, lab, tgt, n.group(1) if n else counts.get(lab, ""), "Y" if pre else "", note])
        by = defaultdict(int)
        for r in findings:
            by[r[0]] += 1
        print(f"\n{len([n for n in names if touchable(n)])} labels checked (Comcast mirror and system labels skipped).")
        for k, v in sorted(by.items()):
            print(f"  {v:4}  {k}")
        print(f"\nPlan written to {plan_path}. NOTHING WAS CHANGED.")
        print("Edit the 'approve' column (Y to apply), then re-run with --apply. REPORT_* rows are information only.")
        return

    plans = sorted((os.path.join(a.out, f) for f in os.listdir(a.out) if re.match(r"label_tidy_plan.*\.csv$", f)),
                   key=os.path.getmtime)
    if not plans:
        sys.exit("No label_tidy_plan.csv found. Run the dry run first.")
    plan_path = plans[-1]   # newest plan
    print(f"Using plan: {plan_path}")
    with open(plan_path, encoding="utf-8-sig", newline="") as f:
        approved = {(r["action"], r["label"]) for r in csv.DictReader(f) if r["approve"].strip().upper() == "Y"}
    todo_w = [w for w in work if (w[0], w[1]) in approved]
    todo_r = [(act, lab, tgt) for act, lab, tgt, _n in findings if act == "RENAME_ARCHIVE" and (act, lab) in approved]
    todo_c = sorted([lab for act, lab, _t, _n in findings if act in ("CREATE_PARENT", "CREATE_ARCHIVE") and (act, lab) in approved],
                    key=lambda s: (s.count("/"), s))
    nmsg = sum(len(w[3]) for w in todo_w)
    print(f"Approved: {len(todo_c)} labels to create (no mail touched), {len(todo_w)} label clean-ups touching {nmsg} messages, "
          f"{len(todo_r)} renames.")
    if not todo_w and not todo_r and not todo_c:
        print("Nothing approved. Nothing changed.")
        return
    phrase = f"TIDY {len(todo_c) + nmsg + len(todo_r)}"
    if input(f"Type exactly '{phrase}' to continue, anything else cancels: ").strip() != phrase:
        print("Cancelled. Nothing was changed.")
        return
    log = os.path.join(a.out, "tidy_log.csv")
    with open(log, "a", newline="", encoding="utf-8-sig") as lf:
        lw = csv.writer(lf)
        for lab in todo_c:   # parents first (shallowest first), so Gmail nests every child under a real parent
            gm = ex.live(gm)
            typ, resp = gm.create(q(lab))
            lw.writerow([time.strftime("%Y-%m-%dT%H:%M:%S"), "CREATE", "", lab, ""])
            print(f"  CREATE {lab}: {typ}" + ("" if typ == "OK" else f" ({resp})"))
        for act, lab, tgt, uids in todo_w:
            gm = ex.live(gm)
            if act == "MOVE_TO_GENERAL":
                gm.create(q(tgt))   # ok if it exists
            typ, _ = gm.select(q(lab))   # read-write
            if typ != "OK":
                print(f"  cannot open {lab}; skipped")
                continue
            for i in range(0, len(uids), 200):
                chunk = b",".join(uids[i:i + 200]).decode()
                if act == "MOVE_TO_GENERAL":
                    typ, _ = gm.uid("STORE", chunk, "+X-GM-LABELS", f"({q(tgt)})")
                    if typ != "OK":
                        sys.exit(f"Could not add {tgt}; parent label left in place. Stopped.")
                typ, _ = gm.uid("STORE", chunk, "-X-GM-LABELS", f"({q(lab)})")
                if typ != "OK":
                    sys.exit(f"Could not remove {lab} from a chunk. Stopped; nothing was lost.")
                for u in chunk.split(","):
                    lw.writerow([time.strftime("%Y-%m-%dT%H:%M:%S"), act, u, lab, tgt])
            print(f"  {act} {lab}: {len(uids)} messages")
        for act, lab, tgt in todo_r:
            gm = ex.live(gm)
            typ, _ = gm.rename(q(lab), q(tgt))
            lw.writerow([time.strftime("%Y-%m-%dT%H:%M:%S"), act, "", lab, tgt])
            print(f"  RENAME {lab} -> {tgt}: {typ}")
    print(f"\nDone. Log: {log}. No messages were deleted.")


if __name__ == "__main__":
    main()
