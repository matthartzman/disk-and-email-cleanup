@echo off
if "%CLEANUP_ROOT%"=="" set CLEANUP_ROOT=C:\Projects\Disk and Email Cleanup
rem SUPERSEDED 2026-11-15 by the nightly job (nightly_inbox_cleanup.py, step "archive"). Still works by hand.  Monthly Comcast -> Gmail archive. Double-click, or run:  monthly_comcast_archive.bat apply
rem Default = DRY RUN (copies nothing). Add the word "apply" to copy. Nothing is ever removed from Comcast here.
rem Inbox is included; bulk mail, noise-list senders and messages over 10 MB are skipped; keep_senders.txt always wins.
rem If more than 5,000 messages are listed, run it again (Gmail throttles uploads; each run copies up to 5,000).
setlocal
set "D=%~dp0"
for /f %%i in ('powershell -NoProfile -Command "Get-Date -Format yyyy-MM-dd_HHmm"') do set "STAMP=%%i"
set "OUT=%CLEANUP_ROOT%\work\archive_monthly_%STAMP%"
for /f "delims=" %%a in ('python -c "import sys; sys.path.insert(0, r'%CLEANUP_ROOT%\scripts'); from cleanup_paths import addr; print(addr('comcast'))"') do set "COMCAST_ADDR=%%a"
for /f "delims=" %%a in ('python -c "import sys; sys.path.insert(0, r'%CLEANUP_ROOT%\scripts'); from cleanup_paths import addr; print(addr('gmail'))"') do set "GMAIL_ADDR=%%a"
set "MODE="
if /i "%~1"=="apply" set "MODE=--apply --max 5000"
if defined MODE (echo MODE: APPLY - copying up to 5000 messages) else (echo MODE: DRY RUN - nothing will be copied. Re-run with the word "apply" to copy.)
echo Output folder: %OUT%
echo.
python "%D%archive_comcast_to_gmail.py" --comcast-user %COMCAST_ADDR% --gmail-user %GMAIL_ADDR% --out "%OUT%" --include-inbox --skip-bulk --skip-domains-file "%CLEANUP_ROOT%\data\nightly\comcast_noise_senders.txt" --keep-senders-file "%CLEANUP_ROOT%\data\nightly\keep_senders.txt" --max-size-mb 10 %MODE%
echo.
echo Done. Report: %OUT%\archive_report.csv
pause
