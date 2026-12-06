#!/usr/bin/env python3
"""survey_mailboxes.py - READ-ONLY folder/count survey of M365, Comcast and Gmail. Changes nothing."""
import imaplib, os, sys, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cleanup_paths import addr
import nightly_setup as ns
import m365_inbox_sweep as ms
sec = ns.load_secrets()
tok = ns.m365_refresh(sec)
G = ms.GRAPH
print("=== M365 ===")
def walk(url, prefix, depth=0):
    while url:
        d = ms.http("GET", url, tok)
        for f in d.get("value", []):
            p = prefix + f["displayName"]
            print(f"{'  '*depth}{p}  total={f['totalItemCount']} unread={f['unreadItemCount']} children={f['childFolderCount']}")
            if f["childFolderCount"]:
                walk(f"{G}/me/mailFolders/{f['id']}/childFolders?$top=100", p + "/", depth + 1)
        url = d.get("@odata.nextLink")
walk(f"{G}/me/mailFolders?$top=100&includeHiddenFolders=false", "")
for n in ("recoverableitemsdeletions",):
    pass
for pw, host, user in ((sec["comcast"], "imap.comcast.net", addr('comcast')), (sec["gmail"], "imap.gmail.com", addr('gmail'))):
    print(f"=== {host} ===")
    m = imaplib.IMAP4_SSL(host, 993, timeout=120); m.login(user, pw)
    typ, lst = m.list()
    for l in lst:
        s = l.decode("utf-8", "replace")
        name = s.rsplit(' "/" ', 1)[-1] if ' "/" ' in s else s.rsplit(" ", 1)[-1]
        name = name.strip('"')
        t, r = m.status('"%s"' % name, "(MESSAGES)")
        print(f"{name}  {r[0].decode() if t=='OK' else t}  {s.split(')')[0]})")
    m.logout()
