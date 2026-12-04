# Runs the eIDSR weekly report using the saved, encrypted DHIS2 login.
# Keep this file in the same folder as updated_eidsr_weekly_report.py (C:\eIDSR).

Set-Location $PSScriptRoot

$cred = Import-Clixml "$PSScriptRoot\dhis2_login.xml"
$env:DHIS2_USERNAME = $cred.UserName
$env:DHIS2_PASSWORD = $cred.GetNetworkCredential().Password

$python = "C:\path\to\python.exe"
$script = "$PSScriptRoot\updated_eidsr_weekly_report.py"
$log    = "$PSScriptRoot\last_run.log"

# Everything the script prints is saved to last_run.log so you can read it later.
& $python $script 2>&1 | Out-File -FilePath $log -Encoding utf8
