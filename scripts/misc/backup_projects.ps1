# Nightly mirror of C:\Projects into a folder inside OneDrive (so OneDrive backs it up).
# Skips regenerable folders (venvs, node_modules, caches, build output) and .git (GitHub holds the history).
# Server: only state\ and data\ are copied (plan files, gateway config and database). The gateway backup key in
# C:\ProgramData\RetirementPlannerGateway\keys is deliberately NOT copied: keep it in the password manager.
# Run as SYSTEM (the Server folders are admin-only). Usage: backup_projects.ps1 -Dest "<OneDrive folder>" [-WhatIfOnly]
param(
  [Parameter(Mandatory=$true)][string]$Dest,
  [switch]$WhatIfOnly
)
$ErrorActionPreference = 'Continue'
$Src = 'C:\Projects'
if (-not (Test-Path -LiteralPath (Split-Path $Dest -Parent))) { throw "OneDrive parent folder not found: $(Split-Path $Dest -Parent)" }
New-Item -ItemType Directory -Force -Path $Dest | Out-Null
$log = Join-Path $Dest '_backup_log.txt'
function L($m) { ("{0:yyyy-MM-dd HH:mm:ss} {1}" -f (Get-Date), $m) | Add-Content -LiteralPath $log }
if ((Test-Path $log) -and ((Get-Item $log).Length -gt 512KB)) { Move-Item $log "$log.old" -Force }

$commonXD = '.venv','venv','node_modules','__pycache__','.mypy_cache','.pytest_cache','.ruff_cache','.git','.claude','.superpowers','.aider.tags.cache.v4'
$commonXF = '*.pyc','*.tmp','Thumbs.db'

# name -> @{ src; dest sub folder; extra excluded dirs; minimum file count that must exist before mirroring }
$jobs = @(
  @{ n='Provenance';           s="$Src\Provenance";                              d='Provenance';           xd=@();                                                     min=50 },
  @{ n='ROM Tester';           s="$Src\ROM Tester";                              d='ROM Tester';           xd=@('build');                                              min=3  },
  @{ n='Disk and Email Cleanup'; s="$Src\Disk and Email Cleanup";                d='Disk and Email Cleanup'; xd=@();                                                   min=20 },
  @{ n='Retirement Planner';   s="$Src\Retirement Planning\Retirement Planner";  d='Retirement Planner';   xd=@('build','dist','output','documentation\archive');       min=200 },
  @{ n='Server state';         s="$Src\Retirement Planning\Server\state";        d='Server\state';         xd=@();                                                     min=1  },
  @{ n='Server data';          s="$Src\Retirement Planning\Server\data";         d='Server\data';          xd=@();                                                     min=1  }
)

L "=== start (WhatIfOnly=$WhatIfOnly) ==="
$worst = 0
foreach ($j in $jobs) {
  if (-not (Test-Path -LiteralPath $j.s)) { L "SKIP $($j.n): source missing"; $worst = [Math]::Max($worst,8); continue }
  $count = (Get-ChildItem -LiteralPath $j.s -Recurse -File -Force -ErrorAction SilentlyContinue | Select-Object -First ($j.min) | Measure-Object).Count
  if ($count -lt $j.min) { L "SKIP $($j.n): only $count files found (< $($j.min)); refusing to mirror so the backup is not emptied"; $worst = [Math]::Max($worst,8); continue }
  $target = Join-Path $Dest $j.d
  $xd = @($commonXD) + @($j.xd | ForEach-Object { Join-Path $j.s $_ })
  $args = @($j.s, $target, '/MIR', '/COPY:DAT', '/DCOPY:DAT', '/R:1', '/W:2', '/NFL', '/NDL', '/NP', '/NJH', '/XJ', '/XD') + $xd + @('/XF') + $commonXF
  if ($WhatIfOnly) { $args += '/L' }
  $out = & robocopy @args 2>&1
  $rc = $LASTEXITCODE
  $sum = ($out | Select-String -Pattern 'Files :|Bytes :' | ForEach-Object { $_.Line.Trim() }) -join ' | '
  L "$($j.n): robocopy exit $rc  $sum"
  # robocopy still prints ERROR lines under /NFL; log them so a failed file can be named (first 20 per job).
  $errs = @($out | Where-Object { $_ -match 'ERROR \d+ \(0x' -or $_ -match '^\s*(The process cannot access|Access is denied|The system cannot)' } | ForEach-Object { "$_".Trim() })
  if ($errs.Count -gt 0) { $errs | Select-Object -First 20 | ForEach-Object { L "   $($j.n) problem: $_" } }
  if ($rc -ge 8) { $worst = [Math]::Max($worst,$rc) }
}
L "=== done (worst exit $worst) ==="
exit $(if ($worst -ge 8) { 1 } else { 0 })
