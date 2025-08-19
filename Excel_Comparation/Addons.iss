; -- Inno Setup Script for Addon Installer (No Admin Required) --

[Setup]
AppName=Addon
AppVersion=1.1
AppPublisher=Manchu Uday
DefaultDirName={localappdata}\Addon
DefaultGroupName=Addon
OutputDir=C:\Users\Doctus.DBS\Fchanges\Converter\InstallerOutput
OutputBaseFilename=AddonInstaller
Compression=lzma
SolidCompression=yes
DisableProgramGroupPage=yes
SetupIconFile=C:\Users\Doctus.DBS\Fchanges\Converter\publish\file.ico
PrivilegesRequired=none
CloseApplications=yes
RestartApplications=no

[Files]
Source: "C:\Users\Doctus.DBS\Fchanges\Converter\publish\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Addon"; Filename: "{app}\Converter.exe"; WorkingDir: "{app}"; IconFilename: "{app}\file.ico"
Name: "{userdesktop}\Addon"; Filename: "{app}\Converter.exe"; WorkingDir: "{app}"; IconFilename: "{app}\file.ico"

[Tasks]
Name: "desktopicon"; Description: "Create a &desktop shortcut"; GroupDescription: "Additional icons:"; Flags: checkedonce

[Run]
Filename: "{app}\Converter.exe"; Description: "Launch Addon"; Flags: nowait postinstall skipifsilent
