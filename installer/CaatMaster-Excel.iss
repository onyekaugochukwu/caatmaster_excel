; One-click, per-user installer for CaatMaster for Excel (no administrator rights).
; Installs the add-in (.xll matching Office's bitness) and the bundled engine to
; %LOCALAPPDATA%\Programs\CaatMaster for Excel, and tells Excel to load the add-in at start.
; Uninstall (Settings > Apps) removes the files and the Excel registration.
; Build: iscc /DAppVersion=0.2.0 /DSourceDir=..\package\CaatMaster installer\CaatMaster-Excel.iss
#ifndef AppVersion
  #define AppVersion "0.2.0"
#endif
#ifndef SourceDir
  #define SourceDir "..\package\CaatMaster"
#endif

[Setup]
AppId={{8C4F2E61-7B3A-4D0E-9A55-CA47E7CE2026}
AppName=CaatMaster for Excel
AppVersion={#AppVersion}
AppPublisher=CaatMaster
DefaultDirName={localappdata}\Programs\CaatMaster for Excel
PrivilegesRequired=lowest
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableReadyPage=yes
OutputDir=..\dist
OutputBaseFilename=CaatMaster-Excel-Setup-{#AppVersion}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
UninstallDisplayName=CaatMaster for Excel
CloseApplications=yes

[Files]
Source: "{#SourceDir}\CaatMaster-AddIn64-packed.xll"; DestDir: "{app}"; DestName: "CaatMaster-AddIn.xll"; Check: Office64; Flags: ignoreversion
Source: "{#SourceDir}\CaatMaster-AddIn-packed.xll"; DestDir: "{app}"; DestName: "CaatMaster-AddIn.xll"; Check: not Office64; Flags: ignoreversion
Source: "{#SourceDir}\engine\*"; DestDir: "{app}\engine"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#SourceDir}\SMOKE_TEST.md"; DestDir: "{app}"; Flags: ignoreversion

[InstallDelete]
; a clean engine folder on upgrade, never two copies
Type: filesandordirs; Name: "{app}\engine"

[UninstallDelete]
Type: filesandordirs; Name: "{app}"

[Code]
const
  OptionsKey = 'Software\Microsoft\Office\16.0\Excel\Options';

function Office64: Boolean;
var S: String;
begin
  Result := True;   { Office 2019 and later install 64-bit by default }
  if RegQueryStringValue(HKLM64, 'SOFTWARE\Microsoft\Office\ClickToRun\Configuration', 'Platform', S) or
     RegQueryStringValue(HKLM32, 'SOFTWARE\Microsoft\Office\ClickToRun\Configuration', 'Platform', S) then
    Result := CompareText(S, 'x86') <> 0
  else if RegQueryStringValue(HKLM64, 'SOFTWARE\Microsoft\Office\16.0\Outlook', 'Bitness', S) or
          RegQueryStringValue(HKLM32, 'SOFTWARE\Microsoft\Office\16.0\Outlook', 'Bitness', S) then
    Result := CompareText(S, 'x86') <> 0;
end;

function ExcelRunning: Boolean;
begin
  Result := FindWindowByClassName('XLMAIN') <> 0;
end;

function WaitForExcelClosed: Boolean;
begin
  Result := True;
  while ExcelRunning do
    if SuppressibleMsgBox('Please close Excel (save your work first), then click OK.' + #13#10 + 'Click Cancel to stop.',
              mbInformation, MB_OKCANCEL, IDCANCEL) = IDCANCEL then
    begin
      Result := False;
      Exit;
    end;
end;

function InitializeSetup: Boolean;
begin
  Result := WaitForExcelClosed;
end;

function InitializeUninstall: Boolean;
begin
  Result := WaitForExcelClosed;
end;

function OpenName(I: Integer): String;
begin
  if I = 0 then Result := 'OPEN' else Result := 'OPEN' + IntToStr(I);
end;

{ Excel loads add-ins listed as OPEN, OPEN1, OPEN2... with no gaps. }
procedure RegisterAddIn;
var I: Integer; V, Xll: String;
begin
  Xll := ExpandConstant('{app}\CaatMaster-AddIn.xll');
  I := 0;
  while RegQueryStringValue(HKCU, OptionsKey, OpenName(I), V) do
  begin
    if Pos('CaatMaster-AddIn', V) > 0 then Exit;   { already registered: files were just updated }
    I := I + 1;
  end;
  RegWriteStringValue(HKCU, OptionsKey, OpenName(I), '/R "' + Xll + '"');
end;

procedure UnregisterAddIn;
var I, N: Integer; V: String; Keep: TArrayOfString;
begin
  I := 0; N := 0;
  SetArrayLength(Keep, 0);
  while RegQueryStringValue(HKCU, OptionsKey, OpenName(I), V) do
  begin
    if Pos('CaatMaster-AddIn', V) = 0 then
    begin
      SetArrayLength(Keep, N + 1);
      Keep[N] := V;
      N := N + 1;
    end;
    RegDeleteValue(HKCU, OptionsKey, OpenName(I));
    I := I + 1;
  end;
  for I := 0 to N - 1 do
    RegWriteStringValue(HKCU, OptionsKey, OpenName(I), Keep[I]);
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then RegisterAddIn;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usUninstall then
  begin
    UnregisterAddIn;
    { silent uninstalls keep settings (default answer: No) }
    if SuppressibleMsgBox('Also delete CaatMaster settings and logs?' + #13#10 + '(Shared with the CaatMaster desktop app if you use it. Your .caat projects are not touched.)',
              mbConfirmation, MB_YESNO or MB_DEFBUTTON2, IDNO) = IDYES then
    begin
      DelTree(ExpandConstant('{localappdata}\CaatMaster'), True, True, True);
      DeleteFile(ExpandConstant('{%USERPROFILE}\.caatmaster\settings.json'));
    end;
  end;
end;
