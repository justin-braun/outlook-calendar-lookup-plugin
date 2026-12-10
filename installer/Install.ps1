# Per-user install of Free Time Finder. No administrator rights needed:
# files go to %LOCALAPPDATA%, registration goes to HKCU only.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms

$name    = 'FreeTimeFinder'
$source  = $PSScriptRoot
$target  = Join-Path $env:LOCALAPPDATA $name
$addinKey  = "HKCU:\Software\Microsoft\Office\Outlook\Addins\$name"
$trustKey  = "HKCU:\Software\Microsoft\VSTO\Security\Inclusion\b6a1b0e2-5d77-4c0f-9d0a-6f2f4f5a8c11"
$uninstKey = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\$name"

function Fail($msg) {
    [System.Windows.Forms.MessageBox]::Show($msg, 'Free Time Finder setup', 'OK', 'Error') | Out-Null
    exit 1
}

# Prerequisites: .NET Framework 4.8 and the VSTO runtime (both ship with Windows 11 / Microsoft 365 Apps).
$release = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue).Release
if (-not $release -or $release -lt 528040) { Fail '.NET Framework 4.8 is required.' }
$vstoFound = (Test-Path 'HKLM:\SOFTWARE\Microsoft\VSTO Runtime Setup\v4R') -or
    (Test-Path 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4R') -or
    (Test-Path "$env:ProgramFiles\Common Files\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe") -or
    (Test-Path "${env:ProgramFiles(x86)}\Common Files\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe") -or
    (Test-Path "$env:windir\Microsoft.NET\assembly\GAC_MSIL\Microsoft.VisualStudio.Tools.Applications.Runtime") -or
    (Test-Path "$env:windir\assembly\GAC_MSIL\Microsoft.VisualStudio.Tools.Applications.Runtime")
if (-not $vstoFound) {
    $r = [System.Windows.Forms.MessageBox]::Show("Couldn't find the Visual Studio Tools for Office Runtime, which add-ins like this one need. It normally comes with Microsoft 365 Apps.`r`n`r`nInstall anyway? If the add-in doesn't appear in Outlook, install the runtime and run setup again.", 'Free Time Finder setup', 'YesNo', 'Warning')
    if ($r -ne 'Yes') { exit 1 }
}

if (Get-Process OUTLOOK -ErrorAction SilentlyContinue) {
    $r = [System.Windows.Forms.MessageBox]::Show('Outlook is running. Close it and click OK to continue, or Cancel to stop.', 'Free Time Finder setup', 'OKCancel', 'Information')
    if ($r -ne 'OK') { exit 1 }
}

# Strip the "from the internet" mark from the extracted files before copying them.
Get-ChildItem $source -File | Unblock-File -ErrorAction SilentlyContinue

New-Item -ItemType Directory -Force -Path $target | Out-Null
Get-ChildItem $source -File | Where-Object { $_.Extension -in '.dll','.vsto','.manifest','.cer','.ps1' } |
    ForEach-Object { Copy-Item $_.FullName -Destination $target -Force }

# Files that came from a download or email carry a "from the internet" mark that makes VSTO treat the add-in as untrusted.
Get-ChildItem $target -File | Unblock-File

$vstoPath = Join-Path $target "$name.vsto"
$vstoUri  = ([Uri]$vstoPath).AbsoluteUri

# Trust the (self-signed) publisher for this user only.
$cer = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 (Join-Path $target "$name.cer")
# Remove an entry written by an earlier version of this installer (braced key name).
Remove-Item "HKCU:\Software\Microsoft\VSTO\Security\Inclusion\{b6a1b0e2-5d77-4c0f-9d0a-6f2f4f5a8c11}" -Recurse -Force -ErrorAction SilentlyContinue
# Per-user Trusted Publishers store (no admin rights needed).
Import-Certificate -FilePath (Join-Path $target "$name.cer") -CertStoreLocation Cert:\CurrentUser\TrustedPublisher | Out-Null
New-Item -Path $trustKey -Force | Out-Null
Set-ItemProperty $trustKey -Name Url -Value $vstoUri
Set-ItemProperty $trustKey -Name PublicKey -Value $cer.PublicKey.Key.ToXmlString($false)

# Forget any earlier "disabled" or "crashing" decision Outlook saved for this add-in.
foreach ($ver in '16.0','15.0') {
    foreach ($list in 'DisabledItems','CrashingAddinList') {
        $k = "HKCU:\Software\Microsoft\Office\$ver\Outlook\Resiliency\$list"
        if (Test-Path $k) {
            $item = Get-Item $k
            foreach ($n in $item.GetValueNames()) {
                $v = $item.GetValue($n)
                if ($v -is [byte[]] -and [Text.Encoding]::Unicode.GetString($v) -match $name) {
                    Remove-ItemProperty -Path $k -Name $n -ErrorAction SilentlyContinue
                }
            }
        }
    }
}

# Register the add-in with Outlook.
New-Item -Path $addinKey -Force | Out-Null
Set-ItemProperty $addinKey -Name Description  -Value 'Finds meeting times when everyone on a list is free.'
Set-ItemProperty $addinKey -Name FriendlyName -Value 'Free Time Finder'
Set-ItemProperty $addinKey -Name LoadBehavior -Value 3 -Type DWord
Set-ItemProperty $addinKey -Name Manifest     -Value "$vstoUri|vstolocal"

# Apps and features entry (per user).
New-Item -Path $uninstKey -Force | Out-Null
Set-ItemProperty $uninstKey -Name DisplayName     -Value 'Free Time Finder for Outlook'
Set-ItemProperty $uninstKey -Name DisplayVersion  -Value '1.2.1'
Set-ItemProperty $uninstKey -Name Publisher       -Value 'Justin'
Set-ItemProperty $uninstKey -Name InstallLocation -Value $target
Set-ItemProperty $uninstKey -Name UninstallString -Value "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$(Join-Path $target 'Uninstall.ps1')`""
Set-ItemProperty $uninstKey -Name NoModify -Value 1 -Type DWord
Set-ItemProperty $uninstKey -Name NoRepair -Value 1 -Type DWord

[System.Windows.Forms.MessageBox]::Show('Free Time Finder is installed. Start Outlook and look for "Find common free time" on the Home tab.', 'Free Time Finder setup', 'OK', 'Information') | Out-Null
