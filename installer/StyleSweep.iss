; StyleSweep Windows installer (Inno Setup 6, https://jrsoftware.org/isinfo.php)
;
; Installs StyleSweep.dotm into the current user's Word STARTUP folder,
; removing any existing StyleSweep template first. Per-user install:
; no admin rights, no UAC prompt.
;
; Build:  place the built StyleSweep.dotm next to this script, then run
;         iscc StyleSweep.iss
; Output: Output\StyleSweepSetup.exe
;
; See installer/README.md for how to build StyleSweep.dotm itself.

#define AppName "StyleSweep"
#define AppVersion "1.0.0"

[Setup]
AppId={{B7E6C1A4-9D2F-4C8A-8E3B-5A1D6F2E9C04}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher=StyleSweep project
AppPublisherURL=https://markbeachill.github.io/stylesweep/
AppSupportURL=https://github.com/markbeachill/stylesweep/issues
DefaultDirName={userappdata}\StyleSweep
DisableDirPage=yes
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputBaseFilename=StyleSweepSetup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
UninstallDisplayName={#AppName} (Word plugin)

[Files]
; The Word global template, installed straight into STARTUP so Word
; loads it automatically every time it starts.
Source: "StyleSweep.dotm"; DestDir: "{userappdata}\Microsoft\Word\STARTUP"; Flags: ignoreversion
; Keep a copy + licence under the app folder so the uninstaller has a home.
Source: "StyleSweep.dotm"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\LICENSE"; DestDir: "{app}"; Flags: ignoreversion

[InstallDelete]
; Clear any previous StyleSweep template before installing the new one.
Type: files; Name: "{userappdata}\Microsoft\Word\STARTUP\StyleSweep*.dotm"

[UninstallDelete]
Type: files; Name: "{userappdata}\Microsoft\Word\STARTUP\StyleSweep*.dotm"

[Code]
// Ask the user to close Word before installing or uninstalling:
// Word locks templates in STARTUP while it is running.
function WordIsRunning(): Boolean;
begin
  Result := FindWindowByClassName('OpusApp') <> 0;
end;

function InitializeSetup(): Boolean;
begin
  Result := True;
  while WordIsRunning() do
  begin
    if MsgBox('Microsoft Word is running.' + #13#10 + #13#10 +
              'Please save your work and close Word, then click OK to continue.',
              mbInformation, MB_OKCANCEL) = IDCANCEL then
    begin
      Result := False;
      Exit;
    end;
  end;
end;

function InitializeUninstall(): Boolean;
begin
  Result := True;
  while WordIsRunning() do
  begin
    if MsgBox('Microsoft Word is running.' + #13#10 + #13#10 +
              'Please close Word, then click OK to continue removing StyleSweep.',
              mbInformation, MB_OKCANCEL) = IDCANCEL then
    begin
      Result := False;
      Exit;
    end;
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
    MsgBox('StyleSweep is installed.' + #13#10 + #13#10 +
           'Start Word, press Alt+F8, and run CleanText or CleanTextAndTables.' + #13#10 +
           'To add buttons: File > Options > Quick Access Toolbar > Macros.',
           mbInformation, MB_OK);
end;
