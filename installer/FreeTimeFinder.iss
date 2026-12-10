; Per-user installer: no administrator rights, files in %LOCALAPPDATA%, registration in HKCU only.
; Build with installer\Build-Installer.ps1, which defines AppVersion and writes stage\trust.iss.
#ifndef AppVersion
  #define AppVersion "0.0.0"
#endif
#include "stage\trust.iss"

#define AppName "Free Time Finder for Outlook"
#define AddinName "FreeTimeFinder"
#define InclusionKey "Software\Microsoft\VSTO\Security\Inclusion\b6a1b0e2-5d77-4c0f-9d0a-6f2f4f5a8c11"

[Setup]
AppId={{7D3B2C54-1E8A-4F6B-9A0D-5C2E81F4B6A3}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher=Justin Braun
DefaultDirName={localappdata}\{#AddinName}
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableReadyPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=
OutputDir=dist
OutputBaseFilename=FreeTimeFinder-Setup-{#AppVersion}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
UninstallDisplayName={#AppName}
VersionInfoVersion={#AppVersion}
ArchitecturesInstallIn64BitMode=

[Files]
Source: "stage\FreeTimeFinder.dll"; DestDir: "{app}"; Flags: ignoreversion
Source: "stage\FreeTimeFinder.dll.manifest"; DestDir: "{app}"; Flags: ignoreversion
Source: "stage\FreeTimeFinder.vsto"; DestDir: "{app}"; Flags: ignoreversion
Source: "stage\Microsoft.Office.Tools.Common.v4.0.Utilities.dll"; DestDir: "{app}"; Flags: ignoreversion
Source: "stage\Microsoft.Office.Tools.Outlook.v4.0.Utilities.dll"; DestDir: "{app}"; Flags: ignoreversion
Source: "stage\FreeTimeFinder.cer"; DestDir: "{app}"; Flags: ignoreversion

[InstallDelete]
; Leftovers from the PowerShell/zip installer.
Type: files; Name: "{app}\Install.ps1"
Type: files; Name: "{app}\Uninstall.ps1"

[Registry]
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#AddinName}"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#AddinName}"; ValueType: string; ValueName: "Description"; ValueData: "Finds meeting times when everyone on a list is free."
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#AddinName}"; ValueType: string; ValueName: "FriendlyName"; ValueData: "Free Time Finder"
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#AddinName}"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: 3
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#AddinName}"; ValueType: string; ValueName: "Manifest"; ValueData: "{code:VstoUri}|vstolocal"
Root: HKCU; Subkey: "{#InclusionKey}"; Flags: uninsdeletekey
Root: HKCU; Subkey: "{#InclusionKey}"; ValueType: string; ValueName: "Url"; ValueData: "{code:VstoUri}"
Root: HKCU; Subkey: "{#InclusionKey}"; ValueType: string; ValueName: "PublicKey"; ValueData: "{#PublicKeyXml}"
; Entry written by the earlier PowerShell installer; the Inno entry replaces it.
Root: HKCU; Subkey: "Software\Microsoft\Windows\CurrentVersion\Uninstall\{#AddinName}"; Flags: deletekey

[Run]
Filename: "{sys}\certutil.exe"; Parameters: "-user -addstore -f TrustedPublisher ""{app}\FreeTimeFinder.cer"""; Flags: runhidden waituntilterminated; StatusMsg: "Trusting the add-in publisher for this user..."

[UninstallRun]
Filename: "{sys}\certutil.exe"; Parameters: "-user -delstore TrustedPublisher ""FreeTimeFinder (self-signed)"""; Flags: runhidden; RunOnceId: "RemoveCert"

[Code]
function VstoUri(Param: String): String;
var
  P: String;
begin
  P := ExpandConstant('{app}\{#AddinName}.vsto');
  StringChangeEx(P, '\', '/', True);
  StringChangeEx(P, ' ', '%20', True);
  Result := 'file:///' + P;
end;

function Net48Present: Boolean;
var
  Release: Cardinal;
begin
  Result := RegQueryDWordValue(HKLM, 'SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full', 'Release', Release) and (Release >= 528040);
end;

function VstoPresent: Boolean;
begin
  Result :=
    RegKeyExists(HKLM, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4R') or
    RegKeyExists(HKLM, 'SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4R') or
    FileExists(ExpandConstant('{commoncf32}\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe')) or
    FileExists(ExpandConstant('{commoncf64}\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe')) or
    DirExists(ExpandConstant('{win}\Microsoft.NET\assembly\GAC_MSIL\Microsoft.VisualStudio.Tools.Applications.Runtime')) or
    DirExists(ExpandConstant('{win}\assembly\GAC_MSIL\Microsoft.VisualStudio.Tools.Applications.Runtime'));
end;

function OutlookRunning: Boolean;
var
  Wmi, Svc, Items: Variant;
begin
  Result := False;
  try
    Wmi := CreateOleObject('WbemScripting.SWbemLocator');
    Svc := Wmi.ConnectServer('.', 'root\cimv2');
    Items := Svc.ExecQuery('SELECT ProcessId FROM Win32_Process WHERE Name = ''OUTLOOK.EXE''');
    Result := Items.Count > 0;
  except
  end;
end;

function InitializeSetup: Boolean;
begin
  Result := True;
  if not Net48Present then
  begin
    MsgBox('.NET Framework 4.8 is required.', mbError, MB_OK);
    Result := False;
    Exit;
  end;
  if not VstoPresent then
    if MsgBox('Could not find the Visual Studio Tools for Office Runtime, which add-ins like this one need. It normally comes with Microsoft 365 Apps.' + #13#10#13#10 + 'Install anyway? If the add-in does not appear in Outlook, install the runtime and run setup again.', mbConfirmation, MB_YESNO) = IDNO then
    begin
      Result := False;
      Exit;
    end;
  while OutlookRunning do
    if MsgBox('Outlook is running. Close it and click OK to continue, or Cancel to stop.', mbInformation, MB_OKCANCEL) = IDCANCEL then
    begin
      Result := False;
      Exit;
    end;
end;

// Forgets any earlier "disabled" or "crashing" decision Outlook saved for this add-in.
// Done here rather than in a hidden PowerShell script, which endpoint protection flags.
procedure ClearResiliency(Ver, List: String);
var
  Key: String;
  Needle, Data: AnsiString;
  Names: TArrayOfString;
  I, J: Integer;
begin
  Key := 'Software\Microsoft\Office\' + Ver + '\Outlook\Resiliency\' + List;
  if not RegGetValueNames(HKCU, Key, Names) then Exit;
  Needle := '';
  for J := 1 to Length('{#AddinName}') do
    Needle := Needle + Copy('{#AddinName}', J, 1) + #0;
  for I := 0 to GetArrayLength(Names) - 1 do
    if RegQueryBinaryValue(HKCU, Key, Names[I], Data) and (Pos(Needle, Data) > 0) then
      RegDeleteValue(HKCU, Key, Names[I]);
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    ClearResiliency('16.0', 'DisabledItems');
    ClearResiliency('16.0', 'CrashingAddinList');
    ClearResiliency('15.0', 'DisabledItems');
    ClearResiliency('15.0', 'CrashingAddinList');
  end;
end;
