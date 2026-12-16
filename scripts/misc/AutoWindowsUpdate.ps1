# Checks for, downloads and installs pending Windows software updates through the Windows Update COM API.
# Run from an elevated (Administrator) PowerShell. It does not restart the PC; it says when a restart is needed.
Write-Output "Checking for Windows Updates..."
$UpdateSession = New-Object -ComObject Microsoft.Update.Session
$UpdateSearcher = $UpdateSession.CreateUpdateSearcher()
$SearchResult = $UpdateSearcher.Search("IsInstalled=0 and Type='Software' and IsHidden=0")

if ($SearchResult.Updates.Count -eq 0) {
    Write-Output "No new updates found."
} else {
    Write-Output "$($SearchResult.Updates.Count) updates found. Downloading and installing..."
    foreach ($Update in $SearchResult.Updates) {
        if (-not $Update.EulaAccepted) { $Update.AcceptEula() }
        Write-Output "  $($Update.Title)"
    }

    $Downloader = $UpdateSession.CreateUpdateDownloader()
    $Downloader.Updates = $SearchResult.Updates
    $null = $Downloader.Download()

    $Installer = $UpdateSession.CreateUpdateInstaller()
    $Installer.Updates = $SearchResult.Updates
    $InstallResult = $Installer.Install()

    # ResultCode: 2 = succeeded, 3 = succeeded with errors, 4 = failed, 5 = aborted
    Write-Output "Updates installed with result: $($InstallResult.ResultCode)"
    if ($InstallResult.RebootRequired) { Write-Output "A restart is required to finish installing updates." }
}
