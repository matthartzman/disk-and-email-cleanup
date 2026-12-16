# Compares the local project folder with GitHub and checks every tracked file for truncation or damage
# (for example from OneDrive sync). Read only: it never changes, commits or pushes anything.
#
# Usage (PowerShell, from anywhere):
#   .\scripts\misc\check_local_vs_git.ps1                  # checks $env:CLEANUP_ROOT or C:\Projects\Disk and Email Cleanup
#   .\scripts\misc\check_local_vs_git.ps1 -Root "D:\x"    # another clone
#   .\scripts\misc\check_local_vs_git.ps1 -NoFetch        # skip 'git fetch' (offline)
#
# What it reports:
#   GitHub sync     commits not pushed yet, commits on GitHub not pulled yet, files changed or not in git
#   Truncation      empty files, NUL bytes in text files, files much smaller than the committed copy,
#                   OneDrive cloud-only placeholders (not on disk yet)
#   Syntax          Python files that do not compile, PowerShell files that do not parse
# Exit code: 0 = no problems, 1 = at least one problem (warnings alone do not fail).
param(
  [string]$Root = $(if ($env:CLEANUP_ROOT) { $env:CLEANUP_ROOT } else { 'C:\Projects\Disk and Email Cleanup' }),
  [switch]$NoFetch,
  # A modified file this much smaller than its committed copy is reported as possibly truncated.
  [int]$ShrinkPercent = 20
)
$ErrorActionPreference = 'Stop'
$script:problems = 0
$script:warnings = 0
function Problem($m) { $script:problems++; Write-Host "  PROBLEM  $m" -ForegroundColor Red }
function Warn($m)    { $script:warnings++; Write-Host "  WARNING  $m" -ForegroundColor Yellow }
function Ok($m)      { Write-Host "  ok       $m" -ForegroundColor Green }
function Info($m)    { Write-Host "           $m" }
function Section($m) { Write-Host ''; Write-Host $m -ForegroundColor Cyan }

if (-not (Get-Command git -ErrorAction SilentlyContinue)) { throw 'git is not on PATH.' }
if (-not (Test-Path -LiteralPath (Join-Path $Root '.git'))) { throw "Not a git clone: $Root" }
$Root = (Resolve-Path -LiteralPath $Root).Path
function G { & git -C $Root @args 2>$null }

Write-Host "Checking $Root"

# ---------------------------------------------------------------- GitHub sync
Section 'GitHub sync'
if (-not $NoFetch) {
  & git -C $Root fetch --quiet origin 2>$null
  if ($LASTEXITCODE -ne 0) { Warn 'git fetch failed (offline?). Comparing with the last fetched state.' }
}
$branch = G rev-parse --abbrev-ref HEAD
$upstream = G rev-parse --abbrev-ref --symbolic-full-name '@{u}'
if (-not $upstream) {
  Warn "Branch '$branch' has no upstream on GitHub."
} else {
  $counts = (G rev-list --left-right --count "HEAD...$upstream") -split '\s+'
  $ahead = [int]$counts[0]; $behind = [int]$counts[1]
  if ($ahead -gt 0) {
    Warn "$ahead commit(s) on '$branch' not pushed to $upstream (run: git push):"
    G log --format='%h %ad %s' --date=short "$upstream..HEAD" | ForEach-Object { Info $_ }
  }
  if ($behind -gt 0) {
    Warn "$behind commit(s) on $upstream not pulled yet (run: git pull):"
    G log --format='%h %ad %s' --date=short "HEAD..$upstream" | ForEach-Object { Info $_ }
  }
  if ($ahead -eq 0 -and $behind -eq 0) { Ok "'$branch' matches $upstream" }
}

$status = @(G status --porcelain)
$changed = @{}
foreach ($line in $status) {
  if (-not $line) { continue }
  $code = $line.Substring(0, 2); $path = $line.Substring(3).Trim('"')
  if ($code -eq '??') { Warn "not in git: $path"; continue }
  $changed[$path] = $code
  & git -C $Root diff --quiet --ignore-cr-at-eol -- $path 2>$null
  if ($LASTEXITCODE -eq 0) { Info "changed (line endings only): $path" }
  else { Warn "changed, not committed: $path  (see: git diff -- `"$path`")" }
}
if ($status.Count -eq 0) { Ok 'no uncommitted changes' }

# ---------------------------------------------------------------- truncation
Section 'Truncation and damage'
$textExt = '.py', '.ps1', '.bat', '.cmd', '.md', '.json', '.txt', '.csv', '.gitignore', '.yml', '.yaml'
$RecallOnOpen = 0x40000; $RecallOnDataAccess = 0x400000
$tracked = @(G ls-files)
$py = New-Object System.Collections.Generic.List[string]
$ps = New-Object System.Collections.Generic.List[string]
$bad0 = $script:problems + $script:warnings
foreach ($rel in $tracked) {
  $full = Join-Path $Root $rel
  if (-not (Test-Path -LiteralPath $full)) { Problem "missing on disk: $rel"; continue }
  $item = Get-Item -LiteralPath $full -Force
  $attr = [int]$item.Attributes
  if (($attr -band $RecallOnDataAccess) -or ($attr -band $RecallOnOpen) -or ($item.Attributes -band [IO.FileAttributes]::Offline)) {
    Warn "cloud-only (OneDrive placeholder, not downloaded): $rel"
    continue   # reading it would download it; checked again once it is local
  }
  $committed = [long](G cat-file -s "HEAD:$rel")
  if ($item.Length -eq 0 -and $committed -gt 0) { Problem "empty file (committed copy is $committed bytes): $rel"; continue }
  if ($changed.ContainsKey($rel) -and $committed -gt 0 -and $item.Length -lt $committed * (100 - $ShrinkPercent) / 100) {
    $pct = [int](100 - 100 * $item.Length / $committed)
    Warn "$pct% smaller than the committed copy ($($item.Length) vs $committed bytes), check for truncation: $rel"
  }
  $ext = [IO.Path]::GetExtension($rel).ToLower()
  if ($rel -like '*.gitignore') { $ext = '.gitignore' }
  if ($textExt -contains $ext) {
    $bytes = [IO.File]::ReadAllBytes($full)
    $nul = [Array]::IndexOf($bytes, [byte]0)
    if ($nul -ge 0) { Problem "NUL bytes from offset $nul (typical of an interrupted sync): $rel" }
  }
  if ($ext -eq '.py') { $py.Add($full) }
  if ($ext -eq '.ps1') { $ps.Add($full) }
}
if ($script:problems + $script:warnings -eq $bad0) { Ok "$($tracked.Count) tracked files present, none empty, cloud-only or NUL-filled" }

# ---------------------------------------------------------------- syntax
Section 'Syntax'
$bad0 = $script:problems
foreach ($f in $ps) {
  $tokens = $null; $errs = $null
  [void][System.Management.Automation.Language.Parser]::ParseFile($f, [ref]$tokens, [ref]$errs)
  foreach ($e in $errs) {
    Problem ("PowerShell parse error, {0} line {1}: {2}" -f $f.Substring($Root.Length + 1), $e.Extent.StartLineNumber, $e.Message)
  }
}
$python = Get-Command python -ErrorAction SilentlyContinue
if (-not $python) { $python = Get-Command py -ErrorAction SilentlyContinue }
if (-not $python) {
  Warn 'Python not found on PATH: .py files were not compiled.'
} elseif ($py.Count -gt 0) {
  # compile() in memory, so no __pycache__ folders are written into the project.
  $code = 'import sys, warnings' + "`n" +
          'warnings.simplefilter("ignore")' + "`n" +
          'for p in sys.argv[1:]:' + "`n" +
          '    try: compile(open(p, "rb").read(), p, "exec")' + "`n" +
          '    except Exception as e: print("%s|%s|%s" % (p, getattr(e, "lineno", "?"), getattr(e, "msg", e)))'
  $out = & $python.Source -c $code @py 2>&1
  foreach ($l in $out) {
    $p = "$l".Split('|')
    if ($p.Count -ge 3) { Problem ("Python does not compile, {0} line {1}: {2}" -f $p[0].Substring($Root.Length + 1), $p[1], $p[2]) }
    else { Warn "python: $l" }
  }
}
if ($script:problems -eq $bad0) { Ok "$($py.Count) Python and $($ps.Count) PowerShell files parse" }

# ---------------------------------------------------------------- summary
Section 'Summary'
if ($script:problems -gt 0) { Write-Host "  $($script:problems) problem(s), $($script:warnings) warning(s)" -ForegroundColor Red; exit 1 }
if ($script:warnings -gt 0) { Write-Host "  no problems, $($script:warnings) warning(s)" -ForegroundColor Yellow; exit 0 }
Write-Host '  all clear' -ForegroundColor Green
exit 0
