; Inno Setup 6 script for PowerPoint to PDF Converter.
; 1) Build the one-folder app first:   scripts\build.bat
; 2) Compile this script:              "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" installer\PowerPointToPDF.iss
; Output: installer\Output\PowerPointToPDF-Setup-<version>.exe
; LibreOffice is not bundled; the installer warns if it is missing.

#define MyAppName "PowerPoint to PDF Converter"
#define MyAppVersion "1.0.0"
#define MyAppPublisher "PowerPoint to PDF Converter contributors"
#define MyAppExeName "PowerPointToPDF.exe"

[Setup]
AppId={{6F1C2C3E-5B7A-4C1E-9C55-3A4B2F8E7D10}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\PowerPointToPDF
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
LicenseFile=..\LICENSE
OutputDir=Output
OutputBaseFilename=PowerPointToPDF-Setup-{#MyAppVersion}
SetupIconFile=..\assets\icons\app.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequiredOverridesAllowed=dialog

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
Source: "..\dist\PowerPointToPDF\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent

[Code]
function LibreOfficeInstalled(): Boolean;
begin
  Result := RegKeyExists(HKLM64, 'SOFTWARE\LibreOffice\UNO\InstallPath') or
            RegKeyExists(HKLM32, 'SOFTWARE\LibreOffice\UNO\InstallPath') or
            FileExists(ExpandConstant('{commonpf64}\LibreOffice\program\soffice.exe')) or
            FileExists(ExpandConstant('{commonpf32}\LibreOffice\program\soffice.exe'));
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  ErrorCode: Integer;
begin
  if (CurStep = ssPostInstall) and (not LibreOfficeInstalled()) and (not WizardSilent()) then
  begin
    if MsgBox('LibreOffice (free) is required to convert presentations, but it was not found.' + #13#10 + #13#10 +
              'Open the LibreOffice download page now?', mbConfirmation, MB_YESNO) = IDYES then
      ShellExec('open', 'https://www.libreoffice.org/download/download-libreoffice/', '', '', SW_SHOWNORMAL,
                ewNoWait, ErrorCode);
  end;
end;
