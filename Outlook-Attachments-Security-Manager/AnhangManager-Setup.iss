; Inno Setup-Skript: erzeugt EINE Installationsdatei für den Outlook Anhangmanager
; Ablage: im Projektordner neben der .vbproj. Vorher in Visual Studio mit "Release" erstellen.

#define AppName    "Outlook Anhangmanager"
#define AppVersion "1.0.0"
#define AddInName  "Outlook-Attachments-Security-Manager"

[Setup]
AppId={{F0630022-9DB1-4618-8C0E-C52C7BD2F129}
AppName={#AppName}
AppVersion={#AppVersion}
DefaultDirName={autopf}\Outlook Anhangmanager
DisableProgramGroupPage=yes
DisableDirPage=yes
PrivilegesRequired=admin
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=Setup
OutputBaseFilename=AnhangManager-Setup-{#AppVersion}
Compression=lzma2
SolidCompression=yes
UninstallDisplayName={#AppName}

[Languages]
Name: "de"; MessagesFile: "compiler:Languages\German.isl"

[Files]
Source: "bin\Release\*.dll";      DestDir: "{app}"; Flags: ignoreversion
Source: "bin\Release\*.vsto";     DestDir: "{app}"; Flags: ignoreversion
Source: "bin\Release\*.manifest"; DestDir: "{app}"; Flags: ignoreversion

[Registry]
; Anmeldung bei Outlook für alle Benutzer – 64-Bit-Office
Root: HKLM64; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#AddInName}"; Flags: uninsdeletekey; Check: IsWin64
Root: HKLM64; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#AddInName}"; ValueType: string; ValueName: "FriendlyName"; ValueData: "{#AppName}"; Check: IsWin64
Root: HKLM64; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#AddInName}"; ValueType: string; ValueName: "Description"; ValueData: "Anhang-Dateitypen sperren und freigeben (Level1Add/Level1Remove)"; Check: IsWin64
Root: HKLM64; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#AddInName}"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: 3; Check: IsWin64
Root: HKLM64; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#AddInName}"; ValueType: string; ValueName: "Manifest"; ValueData: "file:///{app}\{#AddInName}.vsto|vstolocal"; Check: IsWin64
; – 32-Bit-Office
Root: HKLM32; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#AddInName}"; Flags: uninsdeletekey
Root: HKLM32; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#AddInName}"; ValueType: string; ValueName: "FriendlyName"; ValueData: "{#AppName}"
Root: HKLM32; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#AddInName}"; ValueType: string; ValueName: "Description"; ValueData: "Anhang-Dateitypen sperren und freigeben (Level1Add/Level1Remove)"
Root: HKLM32; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#AddInName}"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: 3
Root: HKLM32; Subkey: "Software\Microsoft\Office\Outlook\Addins\{#AddInName}"; ValueType: string; ValueName: "Manifest"; ValueData: "file:///{app}\{#AddInName}.vsto|vstolocal"

[Code]
// Outlook muss beim Installieren und Deinstallieren geschlossen sein
function OutlookGeschlossen(): Boolean;
begin
  Result := True;
  while FindWindowByClassName('rctrl_renwnd32') <> 0 do
  begin
    if MsgBox('Outlook ist noch geöffnet.' #13#10 'Bitte Outlook schließen und dann auf OK klicken.',
              mbInformation, MB_OKCANCEL) = IDCANCEL then
    begin
      Result := False;
      Exit;
    end;
  end;
end;

function InitializeSetup(): Boolean;
begin
  Result := OutlookGeschlossen();
end;

function InitializeUninstall(): Boolean;
begin
  Result := OutlookGeschlossen();
end;
