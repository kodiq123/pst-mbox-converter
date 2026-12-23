; Inno Setup script. Build with build.ps1, which publishes the binaries first.
#ifndef AppVersion
  #define AppVersion "1.0.0"
#endif
#define AppName "PST MBOX Converter"

[Setup]
AppId={{7B0E3D0C-3C55-4B7E-9E0B-6C6A0D4F2A71}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
VersionInfoVersion={#AppVersion}
AppPublisher=PST MBOX Converter
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
; Installs for the current user without administrator rights; the user may choose all users.
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0.17763
OutputDir=..\dist
OutputBaseFilename=PST-MBOX-Converter-Setup-{#AppVersion}
SetupIconFile=..\src\PstMbox.App\app.ico
UninstallDisplayIcon={app}\PstMboxConverter.exe
UninstallDisplayName={#AppName}
LicenseFile=..\LICENSE
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
ChangesEnvironment=yes
CloseApplications=yes

[Languages]
Name: "ptbr"; MessagesFile: "compiler:Languages\BrazilianPortuguese.isl"
Name: "en"; MessagesFile: "compiler:Default.isl"

[CustomMessages]
ptbr.PathTask=Disponibilizar o comando "pstmbox" no terminal
en.PathTask=Make the "pstmbox" command available in the terminal
ptbr.OpenWith=Converter para Thunderbird (MBOX)
en.OpenWith=Convert to Thunderbird (MBOX)
ptbr.MenuTask=Adicionar "Converter para Thunderbird" ao menu dos arquivos .pst e .ost
en.MenuTask=Add "Convert to Thunderbird" to the menu of .pst and .ost files

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"
Name: "shellmenu"; Description: "{cm:MenuTask}"
Name: "path"; Description: "{cm:PathTask}"; Flags: unchecked

[Files]
Source: "..\dist\app\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\LICENSE"; DestDir: "{app}"; DestName: "LICENSE.txt"; Flags: ignoreversion
Source: "..\THIRD-PARTY-NOTICES.md"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\PstMboxConverter.exe"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\PstMboxConverter.exe"; Tasks: desktopicon

[Registry]
; Adds a menu entry only; the default program of .pst and .ost files is not changed.
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.pst\shell\PstMboxConverter"; ValueType: string; ValueData: "{cm:OpenWith}"; Flags: uninsdeletekey; Tasks: shellmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.pst\shell\PstMboxConverter"; ValueType: string; ValueName: "Icon"; ValueData: "{app}\PstMboxConverter.exe"; Tasks: shellmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.pst\shell\PstMboxConverter\command"; ValueType: string; ValueData: """{app}\PstMboxConverter.exe"" ""%1"""; Tasks: shellmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.ost\shell\PstMboxConverter"; ValueType: string; ValueData: "{cm:OpenWith}"; Flags: uninsdeletekey; Tasks: shellmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.ost\shell\PstMboxConverter"; ValueType: string; ValueName: "Icon"; ValueData: "{app}\PstMboxConverter.exe"; Tasks: shellmenu
Root: HKA; Subkey: "Software\Classes\SystemFileAssociations\.ost\shell\PstMboxConverter\command"; ValueType: string; ValueData: """{app}\PstMboxConverter.exe"" ""%1"""; Tasks: shellmenu

[Run]
Filename: "{app}\PstMboxConverter.exe"; Description: "{cm:LaunchProgram,{#AppName}}"; Flags: nowait postinstall skipifsilent

[Code]
function EnvKey(): String;
begin
  if IsAdminInstallMode then
    Result := 'SYSTEM\CurrentControlSet\Control\Session Manager\Environment'
  else
    Result := 'Environment';
end;

{ Rewrites PATH without our folder, adding it at the end when Add is true. Other entries stay untouched. }
procedure UpdatePath(Add: Boolean);
var
  Old, Rest, Item, New: String;
  P: Integer;
  Found: Boolean;
begin
  if not RegQueryStringValue(HKA, EnvKey(), 'Path', Old) then
  begin
    { Missing is fine; anything unreadable must not be overwritten. }
    if RegValueExists(HKA, EnvKey(), 'Path') or not Add then Exit;
    Old := '';
  end;
  Rest := Old;
  New := '';
  Found := False;
  while Rest <> '' do
  begin
    P := Pos(';', Rest);
    if P = 0 then P := Length(Rest) + 1;
    Item := Copy(Rest, 1, P - 1);
    Delete(Rest, 1, P);
    if CompareText(RemoveBackslashUnlessRoot(Item), ExpandConstant('{app}')) = 0 then
      Found := True
    else if Item <> '' then
    begin
      if New <> '' then New := New + ';';
      New := New + Item;
    end;
  end;
  if Add = Found then Exit;
  if Add then
  begin
    New := Old;
    if (New <> '') and (New[Length(New)] <> ';') then New := New + ';';
    New := New + ExpandConstant('{app}');
  end;
  RegWriteExpandStringValue(HKA, EnvKey(), 'Path', New);
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if (CurStep = ssPostInstall) and WizardIsTaskSelected('path') then UpdatePath(True);
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usUninstall then UpdatePath(False);
end;
