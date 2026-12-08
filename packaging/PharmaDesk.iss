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

[InstallDelete]
Type: files; Name: "{app}\ui\assets\assistant.js"
Type: files; Name: "{app}\ui\assets\assistant.css"

[Icons]
Name: "{userprograms}\PharmaDesk"; Filename: "{app}\PharmaDesk.exe"; WorkingDir: "{app}"

[Run]
Filename: "{app}\PharmaDesk.exe"; Description: "Mở PharmaDesk"; WorkingDir: "{app}"; Flags: nowait postinstall skipifsilent

Filename: "{app}\PharmaDesk.exe"; WorkingDir: "{app}"; Flags: nowait skipifnotsilent; Check: IsAppUpdate

[Code]
function OpenEvent(Access: LongWord; Inherit: Boolean; Name: String): THandle;
  external 'OpenEventW@kernel32.dll stdcall';
function SignalReady(Event: THandle): Boolean;
  external 'SetEvent@kernel32.dll stdcall';
function CloseEvent(Event: THandle): Boolean;
  external 'CloseHandle@kernel32.dll stdcall';

function IsAppUpdate: Boolean;
begin
  Result := ExpandConstant('{param:PDUPDATE|}') <> '';
end;

function InitializeSetup: Boolean;
var
  Nonce: String;
  Event: THandle;
  I: Integer;
begin
  Result := True;
  if not IsAppUpdate then Exit;
  Result := False;
  Nonce := ExpandConstant('{param:PDUPDATE|}');
  if Length(Nonce) <> 32 then Exit;
  for I := 1 to Length(Nonce) do
    if Pos(Nonce[I], '0123456789abcdef') = 0 then Exit;
  if CheckForMutexes('Local\PharmaAutoPhieu.Desktop.v1') then begin
    MsgBox('Hãy đóng cửa sổ Ngủ xuất phiếu rồi bấm cập nhật lại trong PharmaDesk.', mbInformation, MB_OK);
    Exit;
  end;
  Event := OpenEvent(2, False, 'Local\PharmaDesk.Update.' + Nonce);
  if Event = 0 then Exit;
  try
    if not SignalReady(Event) then Exit;
  finally
    CloseEvent(Event);
  end;
  for I := 1 to 300 do begin
    if not CheckForMutexes('Local\PharmaDesk.Goc.Running') then begin
      Result := True;
      Exit;
    end;
    Sleep(100);
  end;
  MsgBox('PharmaDesk chưa thoát xong. Hãy mở lại ứng dụng và thử cập nhật lại.', mbError, MB_OK);
end;
