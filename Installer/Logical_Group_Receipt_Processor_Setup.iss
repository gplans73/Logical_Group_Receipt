#define MyAppName "Logical Group Receipt Processor"
#define MyAppVersion "5.8.71"
#define MyAppPublisher "Logical Group"
#define MyAppExeName "Logical Group Receipt Processor.exe"

[Setup]
AppId={{7E7F0672-17B1-4DB8-9B76-581900000001}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\Logical Group Receipt Processor
DefaultGroupName=Logical Group Receipt Processor
DisableProgramGroupPage=no
OutputDir=.
OutputBaseFilename=Logical_Group_Receipt_Processor_Setup
Compression=lzma
SolidCompression=yes
WizardStyle=modern
SetupLogging=yes
RestartApplications=no
CloseApplicationsFilter=*.exe,*.dll,*.pyd
CloseApplications=yes
SetupIconFile=..\assets\AppIconLGDark.ico
UninstallDisplayIcon={app}\{#MyAppExeName}

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; GroupDescription: "Additional shortcuts:"; Flags: unchecked

[InstallDelete]
Type: filesandordirs; Name: "{app}\*"

[Files]
Source: "..\dist\Logical Group Receipt Processor\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Logical Group Receipt Processor"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; IconFilename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\Logical Group Receipt Processor"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; IconFilename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Launch Logical Group Receipt Processor"; Flags: nowait postinstall skipifsilent

[Code]
function InitializeSetup(): Boolean;
var
  ResultCode: Integer;
begin
  { Force-close any previous running copy before Setup starts copying files. }
  Exec(ExpandConstant('{cmd}'), '/C taskkill /F /T /IM "Logical Group Receipt Processor.exe"', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  Exec(ExpandConstant('{cmd}'), '/C taskkill /F /T /FI "IMAGENAME eq Logical Group Receipt Processor.exe"', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  Result := True;
end;
