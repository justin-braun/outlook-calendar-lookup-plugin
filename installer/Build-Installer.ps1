# Builds the add-in and packages FreeTimeFinder.zip (extract and run Install.cmd; no admin rights).
$ErrorActionPreference = 'Stop'
$root    = Split-Path $PSScriptRoot -Parent
$proj    = Join-Path $root 'src\FreeTimeFinder\FreeTimeFinder.csproj'
$release = Join-Path $root 'src\FreeTimeFinder\bin\Release'
$stage   = Join-Path $PSScriptRoot 'stage'
$out     = Join-Path $PSScriptRoot 'dist'
$thumb   = '03096B1454AB199C8B7CAA9095E74894F845D9EB'
$msbuild = 'C:\Program Files\Microsoft Visual Studio\18\Community\MSBuild\Current\Bin\MSBuild.exe'

& $msbuild $proj -restore:false -p:Configuration=Release -v:minimal -nologo
if ($LASTEXITCODE -ne 0) { throw 'Build failed.' }

Remove-Item $stage,$out -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force $stage,$out | Out-Null
Get-ChildItem $release -File | Where-Object { $_.Extension -in '.dll','.vsto','.manifest' } | Copy-Item -Destination $stage
Copy-Item (Join-Path $PSScriptRoot 'Install.ps1'),(Join-Path $PSScriptRoot 'Uninstall.ps1') $stage
Export-Certificate -Cert "Cert:\CurrentUser\My\$thumb" -FilePath (Join-Path $stage 'FreeTimeFinder.cer') | Out-Null

Set-Content -Path (Join-Path $stage 'Install.cmd') -Encoding ASCII -Value @'
@echo off
rem Per-user install of Free Time Finder. No administrator rights needed.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install.ps1"
'@
Set-Content -Path (Join-Path $stage 'Uninstall.cmd') -Encoding ASCII -Value @'
@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%LOCALAPPDATA%\FreeTimeFinder\Uninstall.ps1"
'@
Set-Content -Path (Join-Path $stage 'README.txt') -Encoding ASCII -Value "Free Time Finder for Outlook`r`n1. Close Outlook.`r`n2. Extract this whole zip to a folder (right-click > Extract All).`r`n3. Double-click Install.cmd. No administrator rights are needed.`r`n4. Open Outlook. Look for 'Find common free time' on the Home tab.`r`nTo remove it: Apps and features, or run Uninstall.cmd."
# Setup.exe (Inno Setup, per-user, no admin). The VSTO trust entry needs the cert's public key as XML.
$ver = ([xml](Get-Content $proj)).Project.PropertyGroup.ApplicationVersion | Where-Object { $_ } | Select-Object -First 1
$ver = ($ver -split '\.')[0..2] -join '.'
$cer = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 (Join-Path $stage 'FreeTimeFinder.cer')
Set-Content -Path (Join-Path $stage 'trust.iss') -Encoding ASCII -Value ('#define PublicKeyXml "' + $cer.PublicKey.Key.ToXmlString($false) + '"')
$iscc = @("$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe","${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
if ($iscc) {
    & $iscc "/DAppVersion=$ver" /Qp (Join-Path $PSScriptRoot 'FreeTimeFinder.iss')
    if ($LASTEXITCODE -ne 0) { throw 'Inno Setup compile failed.' }
} else { Write-Warning 'Inno Setup not found; skipping Setup.exe.' }

$zip = Join-Path $out 'FreeTimeFinder.zip'
Compress-Archive -Path (Join-Path $stage '*') -DestinationPath $zip -Force
Get-Item $zip
