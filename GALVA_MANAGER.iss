#define MyAppName "GALVA MANAGER"
#define MyAppVersion "0.1.0"
#define MyAppPublisher "GALVA MANAGER"
[Setup]
AppId={{A18E0B92-9D21-4B8A-A4CE-7D9B8B31A021}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\GALVA MANAGER
DefaultGroupName=GALVA MANAGER
OutputDir=output
OutputBaseFilename=GALVA_MANAGER_Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesInstallIn64BitMode=x64
PrivilegesRequired=admin
UninstallDisplayIcon={app}\GALVA_MANAGER.exe
[Files]
Source: "dist\GALVA_MANAGER.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "data\*"; DestDir: "{app}\data"; Flags: ignoreversion recursesubdirs createallsubdirs
[Icons]
Name: "{group}\GALVA MANAGER"; Filename: "{app}\GALVA_MANAGER.exe"
Name: "{autodesktop}\GALVA MANAGER"; Filename: "{app}\GALVA_MANAGER.exe"
[Run]
Filename: "{app}\GALVA_MANAGER.exe"; Description: "Lancer GALVA MANAGER"; Flags: postinstall nowait skipifsilent
