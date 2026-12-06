#!/usr/bin/env python3
"""
m365_create_rules.py - creates Outlook (Exchange Online) inbox rules so NEW mail files itself, from m365_filing_rules.txt.
Server-side rules: they run even when Outlook is closed. Microsoft Graph, device-code sign-in (YOU sign in; no password is seen).

Dry run by default: signs in, reads your existing Inbox rules and folders, shows what it WOULD create. Nothing is changed.
--apply   asks you to type CREATE <n>, then creates the rules. It only ADDS rules (named "Auto-file: <folder> (n)");
          it never edits or deletes your existing rules, never deletes mail, and skips anything already created.
--remove-mine  (separate) deletes only rules whose name starts with "Auto-file:" (undo); asks for REMOVE <n>.

Each rule: if the sender is one of up to --per-rule addresses, move to the folder (no mark-as-read, stop processing).
Addresses already covered by one of YOUR existing rules (same sender listed) are skipped.
Needs permission MailboxSettings.ReadWrite; if your tenant blocks it you will see a clear message (then use the table
{M365_FILING}\\outlook_rules_table.md and type the rules in Outlook on the web: Settings > Mail > Rules).

  python m365_create_rules.py [--rules {M365_FILING}\\m365_filing_rules.txt] [--per-rule 40] [--apply]
"""
import os as _cp_os
import sys as _cp_sys
_cp_sys.path.insert(0, _cp_os.path.dirname(_cp_os.path.abspath(__file__)))
from cleanup_paths import M365_FILING
import argparse
import os
import re
import sys
from collections import defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import m365_inbox_sweep as ms
import m365_file_mail as mf

GRAPH = ms.GRAPH
PREFIX = "Auto-file: "
ms.SCOPE = "https://graph.microsoft.com/Mail.ReadWrite https://graph.microsoft.com/MailboxSettings.ReadWrite offline_access"


NEVER = re.compile(r"account-security|accountprotection|security-noreply|ealerts|alerts@|alerts-|tradealerts|password|verif|signin|sign-in", re.I)


def read_rules(path):
    """{folder: [addresses]} from 'from:<address> => <folder>   # tier' lines. Only full addresses become rules."""
    out = defaultdict(list)
    for line in open(path, encoding="utf-8"):
        body = line.split("#")[0].strip()
        if not body.startswith("from:") or "=>" not in body:
            continue
        key, folder = (x.strip() for x in body[5:].split("=>", 1))
        if NEVER.search(key):
            continue                                   # account-security and bank/brokerage alert mail stays in the Inbox
        if re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", key):
            if key.lower() not in out[folder]:
                out[folder].append(key.lower())
    return out


def plan(rules, existing_addrs, per_rule):
    items = []
    for folder, addrs in sorted(rules.items(), key=lambda kv: -len(kv[1])):
        addrs = sorted(a for a in addrs if a not in existing_addrs)
        for i in range(0, len(addrs), per_rule):
            chunk = addrs[i:i + per_rule]
            n = i // per_rule + 1
            items.append((f"{PREFIX}{folder.split('/')[-1]} ({n})", folder, chunk))
    return items


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--rules", default=rf"{M365_FILING}\m365_filing_rules.txt")
    ap.add_argument("--per-rule", type=int, default=40)
    ap.add_argument("--apply", action="store_true")
    ap.add_argument("--remove-mine", action="store_true")
    ap.add_argument("--out", default=str(M365_FILING))
    a = ap.parse_args()

    token = ms.sign_in()
    ms.announce(token)
    url = f"{GRAPH}/me/mailFolders/inbox/messageRules"
    try:
        existing = ms.http("GET", url, token).get("value", [])
    except RuntimeError as e:
        print("\nCould not read Inbox rules:", e)
        print("Your tenant probably does not allow the MailboxSettings permission for this sign-in app.")
        print(f"Fallback: type the rules by hand from {M365_FILING}\\outlook_rules_table.md (Outlook on the web > Settings > Mail > Rules).")
        return 1
    mine = [r for r in existing if r.get("displayName", "").startswith(PREFIX)]
    print(f"Existing Inbox rules: {len(existing)} ({len(mine)} created by this script)")

    if a.remove_mine:
        if not mine:
            print("Nothing to remove.")
            return 0
        if input(f"Type exactly 'REMOVE {len(mine)}' to delete the {len(mine)} Auto-file rules (your own rules stay): ").strip() != f"REMOVE {len(mine)}":
            print("Cancelled.")
            return 0
        for r in mine:
            ms.http("DELETE", f"{url}/{r['id']}", token)
        print(f"Removed {len(mine)} rules.")
        return 0

    covered = set()
    for r in existing:
        if r.get("displayName", "").startswith(PREFIX):
            continue
        for fa in (r.get("conditions") or {}).get("fromAddresses", []) or []:
            covered.add(((fa.get("emailAddress") or {}).get("address") or "").lower())
    have_names = {r.get("displayName") for r in mine}

    paths, _ = mf.get_tree(token)
    rules = read_rules(a.rules)
    items = [i for i in plan(rules, covered, a.per_rule) if i[0] not in have_names]
    missing = sorted({f for _, f, _ in items if f not in paths})
    if missing:
        print("\nThese target folders do not exist in Outlook; their rules will be skipped:", *missing, sep="\n  ")
        items = [i for i in items if i[1] in paths]

    total = sum(len(i[2]) for i in items)
    print(f"\nWould create {len(items)} rules covering {total} senders ({len(covered)} senders already covered by your own rules were skipped):")
    for name, folder, addrs in items:
        print(f"  {name:55} {len(addrs):3} senders -> {folder}")
    if not items:
        return 0
    if not a.apply:
        print("\nDry run: nothing changed. Add --apply to create them.")
        return 0

    if input(f"\nType exactly 'CREATE {len(items)}' to add these {len(items)} rules, anything else cancels: ").strip() != f"CREATE {len(items)}":
        print("Cancelled.")
        return 0
    seq = max([int(r.get("sequence", 0)) for r in existing] + [0])
    made = 0
    for name, folder, addrs in items:
        seq += 1
        body = {"displayName": name, "sequence": seq, "isEnabled": True,
                "conditions": {"fromAddresses": [{"emailAddress": {"address": x}} for x in addrs]},
                "actions": {"moveToFolder": paths[folder], "stopProcessingRules": True}}
        ms.http("POST", url, token, data=body)
        made += 1
        print(f"  created: {name}")
    print(f"\nCreated {made} rules. Undo any time with --remove-mine. Check Outlook on the web > Settings > Mail > Rules.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
