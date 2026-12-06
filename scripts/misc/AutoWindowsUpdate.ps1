Write-Output "Checking for Windows Updates..."
 = New-Object -ComObject Microsoft.Update.Session
 = .CreateUpdateSearcher()
 = .Search("IsInstalled=0")

if (.Updates.Count -eq 0) {
    Write-Output "No new updates found."
} else {
    Write-Output "0 updates found. Downloading and installing..."
     = .CreateUpdateDownloader()
    .Updates = .Updates
    .Download()
    
     = .CreateUpdateInstaller()
    .Updates = .Updates
     = .Install()

    Write-Output "Updates installed with result: "
}
