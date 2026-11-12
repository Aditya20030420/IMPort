; Inno Setup script for the IMPort installer. build_exe.py runs it: ISCC /DVersion=1.5 installer\IMPort.iss
; Installs for the current user only (no administrator prompt) and keeps the same AppId across versions,
; so a newer installer upgrades the old copy in place. The uninstaller it leaves (unins000.exe) is also how
; updater.py tells an installed copy from a loose IMPort.exe.

#ifndef Version
  #define Version "0.0"
#endif

[Setup]
AppId={{A7A2610A-9617-4B7F-B790-404C0A16E00A}
AppName=IMPort
AppVersion={#Version}
AppPublisher=IMPCE Consultants
DefaultDirName={autopf}\IMPort
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir=..\dist
OutputBaseFilename=IMPort-Setup
SetupIconFile=..\brand\import.ico
UninstallDisplayIcon={app}\IMPort.exe
Compression=lzma2
SolidCompression=yes
WizardStyle=modern dynamic
WizardImageFile=wizard-large-1.bmp,wizard-large-1.5.bmp,wizard-large-2.bmp
WizardSmallImageFile=wizard-small-1.bmp,wizard-small-1.5.bmp,wizard-small-2.bmp
CloseApplications=yes
ArchitecturesInstallIn64BitMode=x64compatible

[Files]
Source: "..\dist\onedir\IMPort\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\IMPort"; Filename: "{app}\IMPort.exe"
Name: "{autodesktop}\IMPort"; Filename: "{app}\IMPort.exe"

[Run]
Filename: "{app}\IMPort.exe"; Description: "Open IMPort"; Flags: nowait postinstall skipifsilent

; An uninstall or update used to leave files behind when a copy of IMPort was still running (even one with no
; window), because Windows won't delete a program that is in use. So the running copy is ended first, and
; whatever is left in the install folder is removed with the uninstall.
[UninstallDelete]
Type: filesandordirs; Name: "{app}"

[Code]
procedure EndRunningCopies();
var
  Code: Integer;
begin
  Exec(ExpandConstant('{sys}\taskkill.exe'), '/F /T /IM IMPort.exe', '', SW_HIDE, ewWaitUntilTerminated, Code);
end;

function InitializeSetup(): Boolean;
begin
  EndRunningCopies();
  Result := True;
end;

function InitializeUninstall(): Boolean;
begin
  EndRunningCopies();
  Result := True;
end;
