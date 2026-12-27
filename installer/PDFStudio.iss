; One-click per-user installer. Build: ISCC.exe /DAppVersion=1.7.0 installer\PDFStudio.iss
#ifndef AppVersion
  #define AppVersion "0.0.0"
#endif

[Setup]
AppId={{CE72FB1A-4134-451D-955A-255B0596B069}
AppName=PDF Studio
AppVersion={#AppVersion}
AppPublisher=vsajjadx
; same folder the application itself treats as "installed"
DefaultDirName={localappdata}\Programs\PDF Studio
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableReadyPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
; running copies are force-closed below, so Restart Manager must not touch Explorer
CloseApplications=no
ChangesAssociations=yes
Compression=lzma2
SolidCompression=yes
OutputDir=..
OutputBaseFilename=PDFStudio-Setup
SetupIconFile=..\pdfstudio.ico
UninstallDisplayIcon={app}\PDFStudio.exe
WizardStyle=modern

[InstallDelete]
Type: filesandordirs; Name: "{app}\_internal"

[Files]
Source: "..\dist\PDFStudio\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{userprograms}\PDF Studio"; Filename: "{app}\PDFStudio.exe"

[Run]
Filename: "{app}\PDFStudio.exe"; Parameters: "--install --quiet"; StatusMsg: "Registering PDF Studio..."; Flags: waituntilterminated
Filename: "{app}\PDFStudio.exe"; Description: "Open PDF Studio"; Flags: nowait postinstall skipifsilent

[UninstallRun]
Filename: "{sys}\taskkill.exe"; Parameters: "/F /T /IM PDFStudio.exe"; Flags: runhidden; RunOnceId: "stop"
Filename: "{app}\PDFStudio.exe"; Parameters: "--uninstall --quiet"; Flags: waituntilterminated; RunOnceId: "unregister"

[UninstallDelete]
Type: files; Name: "{app}\*.old"

[Code]
procedure ForceCloseApp;
var
  Code: Integer;
begin
  Exec(ExpandConstant('{sys}\taskkill.exe'), '/F /T /IM PDFStudio.exe', '', SW_HIDE, ewWaitUntilTerminated, Code);
  Sleep(1000);
end;

{ Explorer may keep the thumbnail DLL loaded. A loaded DLL cannot be overwritten, but it can be renamed. }
procedure MoveAsideThumbnailDll;
var
  Dll, Old: String;
begin
  Dll := ExpandConstant('{app}\PDFStudioThumb.dll');
  if FileExists(Dll) then
  begin
    Old := Dll + '.' + GetDateTimeString('yyyymmddhhnnss', #0, #0) + '.old';
    RenameFile(Dll, Old);
  end;
end;

function PrepareToInstall(var NeedsRestart: Boolean): String;
begin
  ForceCloseApp;
  DelTree(ExpandConstant('{app}\*.old'), False, True, False);
  MoveAsideThumbnailDll;
  Result := '';
end;

function InitializeUninstall: Boolean;
begin
  ForceCloseApp;
  Result := True;
end;
