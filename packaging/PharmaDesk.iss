#ifndef BuildVersion
  #error BuildVersion is required
#endif

[Setup]
AppId=PharmaDesk-Goc
AppName=PharmaDesk
AppVersion={#BuildVersion}
DefaultDirName={localappdata}\Programs\PharmaDesk
DisableDirPage=no
AppendDefaultDirName=no
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=..\dist\installer
OutputBaseFilename=PharmaDesk-Setup
SetupIconFile=..\PharmaDesk_GopPhieu.ico
Compression=lzma2/fast
SolidCompression=yes
WizardStyle=modern
AppMutex=Local\PharmaDesk.Goc.Running,Local\PharmaAutoPhieu.Desktop.v1
SetupMutex=PharmaDesk.Goc.Install
RestartApplications=no
UninstallDisplayIcon={app}\PharmaDesk.exe

[Files]
Source: "..\dist\PharmaDesk\*"; Excludes: "\Mau tong.xlsx,\RPT\*,\Excel_xuat\*,\Logs\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs
Source: "..\dist\PharmaDesk\Mau tong.xlsx"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall

[Icons]
Name: "{userprograms}\PharmaDesk"; Filename: "{app}\PharmaDesk.exe"; WorkingDir: "{app}"

[Run]
Filename: "{app}\PharmaDesk.exe"; Description: "Mở PharmaDesk"; WorkingDir: "{app}"; Flags: nowait postinstall skipifsilent
