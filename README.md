# Disk and Email Cleanup

Python and batch scripts that file, sweep and archive mail across three accounts:
Gmail (IMAP), Microsoft 365 (Graph) and Comcast (IMAP).

## Layout

- `scripts/` - the scripts (tracked in git).
- `scripts/cleanup_paths.py` - the single place that defines data, work and archive locations.
- `scripts/misc/` - standalone helpers (e.g. AutoWindowsUpdate.ps1).
- `scripts/misc/check_local_vs_git.ps1` - read-only check before building: compares the local folder with GitHub
  (unpushed commits, uncommitted or untracked files) and flags truncated or damaged files (empty, NUL bytes,
  much smaller than committed, OneDrive cloud-only) and Python/PowerShell files that no longer parse.
- `data/` - live mail rules, decision CSVs, logs and sender lists (not tracked).
- `work/` - scratch output from earlier runs (not tracked).
- `archive/` - one-time runs that are finished (not tracked).
- `docs/` - notes.

## What the scripts do

- `nightly_inbox_cleanup.py` - nightly job: files old unflagged Inbox mail by sender rule for all three accounts. Dry run unless `--apply`.
- `nightly_setup.py` - one-time setup: stores credentials encrypted for the Windows user and registers the scheduled task.
- `gmail_file_mail.py`, `m365_file_mail.py`, `build_*_rules.py`, `prefill_*_decisions.py` - build and apply filing rules.
- `archive_comcast_to_gmail.py`, `monthly_comcast_archive.bat` - copy Comcast mail into Gmail (copy only).
- `gmail_cleanup.py`, `gmail_label_tidy.py`, `gmail_label_fix.py`, `gmail_size_report.py` - Gmail label and size reporting.
- `analyze_archives.py`, `recommend_archives.py`, `survey_mailboxes.py`, `sweep_folders.py` - analysis and sweeps.

Most scripts default to a dry run and require `--apply` (or a typed confirmation) to change mail.

## Configuration

Paths come from `scripts/cleanup_paths.py`. Set the `CLEANUP_ROOT` environment variable to use a different project root;
the default is `C:\Projects\Disk and Email Cleanup`. Credentials are never stored in this repo; they are entered at run
time or stored encrypted by `nightly_setup.py`.
