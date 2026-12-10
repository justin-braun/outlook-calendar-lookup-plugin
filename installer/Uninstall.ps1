# Removes Free Time Finder for the current user. No administrator rights needed.
$ErrorActionPreference = 'SilentlyContinue'
Add-Type -AssemblyName System.Windows.Forms
$name   = 'FreeTimeFinder'
$target = Join-Path $env:LOCALAPPDATA $name

if (Get-Process OUTLOOK) {
    $r = [System.Windows.Forms.MessageBox]::Show('Outlook is running. Close it and click OK to continue, or Cancel to stop.', 'Free Time Finder', 'OKCancel', 'Information')
    if ($r -ne 'OK') { exit 1 }
}

Remove-Item "HKCU:\Software\Microsoft\Office\Outlook\Addins\$name" -Recurse -Force
Remove-Item "HKCU:\Software\Microsoft\VSTO\Security\Inclusion\b6a1b0e2-5d77-4c0f-9d0a-6f2f4f5a8c11" -Recurse -Force
Remove-Item "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\$name" -Recurse -Force
Get-ChildItem Cert:\CurrentUser\TrustedPublisher | Where-Object { $_.Subject -eq 'CN=FreeTimeFinder (self-signed)' } | Remove-Item -Force

# This script runs from the folder being removed, so hand the delete to a detached shell.
Start-Process powershell.exe -WindowStyle Hidden -ArgumentList '-NoProfile','-Command',"Start-Sleep 2; Remove-Item -LiteralPath '$target' -Recurse -Force"
[System.Windows.Forms.MessageBox]::Show('Free Time Finder was removed.', 'Free Time Finder', 'OK', 'Information') | Out-Null
