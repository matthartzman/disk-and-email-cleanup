"""Central path configuration for the disk and email cleanup scripts.

All scripts in this folder import their data/work/archive locations from here
instead of hardcoding C:\\ paths. Set the CLEANUP_ROOT environment variable to
relocate the whole project; otherwise the default below is used.
"""
import os
from pathlib import Path

ROOT = Path(os.environ.get("CLEANUP_ROOT", r"C:\Projects\Disk and Email Cleanup"))

# Live data (copied from the original C:\ working folders)
NIGHTLY = ROOT / "data" / "nightly"
GMAIL_FILING = ROOT / "data" / "gmail-filing"
M365_FILING = ROOT / "data" / "m365-filing"
COMCAST_FILING = ROOT / "data" / "comcast-filing"

# Scratch/output and archive locations
WORK = ROOT / "work"
ARCHIVE = ROOT / "archive"

# One-time, already-finished runs
_ONE_TIME = ARCHIVE / "one-time-2026-11"
GMAIL_CLEANUP = _ONE_TIME / "GmailCleanup"
GMAIL_TIDY = _ONE_TIME / "GmailTidy"
GMAIL_SIZE_REPORT = _ONE_TIME / "GmailSizeReport"
M365_SWEEP = _ONE_TIME / "M365Sweep"

# Personal email addresses are kept out of git: they live in config/addresses.json
# (ignored by git). Copy config/addresses.example.json and fill it in.
CONFIG_FILE = ROOT / "config" / "addresses.json"
_addresses = None


def addr(key):
    """Return one of the configured addresses: 'comcast', 'gmail' or 'work'."""
    global _addresses
    if _addresses is None:
        if not CONFIG_FILE.exists():
            raise RuntimeError(r"Create config\addresses.json, see config\addresses.example.json")
        import json
        with open(CONFIG_FILE, encoding="utf-8") as f:
            _addresses = json.load(f)
    return _addresses[key]
