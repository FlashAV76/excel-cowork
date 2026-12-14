; Excel Cowork - Inno Setup installer
; Deploys the VSTO addin to a client machine:
;   - copies the addin (bin\Release) to Program Files
;   - registers it with Excel (HKLM Addins key, available to all users)
;   - ensures the WebView2 Runtime is installed (downloads if missing)

#define Version "1.0.0"
#define SetupName "ExcelAiAddin"
#define Soft "Excel Cowork"
#define Url "http://www.flashavconverter.com"
#define WebView2Setup "https://go.microsoft.com/fwlink/p/?LinkId=2124703"

[Setup]
AppId={{6A2B4C3E-7F1D-4A6B-9C5E-3A2B1D4E5F6A}
AppName={#=Soft}
AppVersion={#=Version}
AppVerName={#=Soft} {#=Version}
AppPublisher=FlashAV, Corp.
AppPublisherURL={#=Url}
AppSupportURL={#=Url}
AppUpdatesURL={#=Url}
DefaultDirName={commonpf64}\ExcelAiAddin
DefaultGroupName={#=Soft}
OutputBaseFilename={#=SetupName}-{#=Version}-setup
OutputDir=Output
Compression=lzma2
SolidCompression=yes
ArchitecturesInstallIn64BitMode=x64
PrivilegesRequired=admin
DisableDirPage=auto

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
; The addin build output (vsto manifest + dlls + deps + runtimes).
Source: "..\ExcelAiAddin\bin\Release\*"; DestDir: "{app}"; Flags: recursesubdirs createallsubdirs
; stdio→HTTP bridge the CLI launches when the user registers the excel-ai MCP
; server. The add-in copies it to %LOCALAPPDATA%\ExcelAiAddin on first use.
Source: "..\mcp-proxy\bin\Release\net48\win-x64\mcp-proxy.exe"; DestDir: "{app}"; Flags: ignoreversion

[Registry]
; Register the VSTO addin for Excel. HKLM makes it available to all users.
Root: HKLM; Subkey: "Software\Microsoft\Office\Excel\Addins\ExcelAiAddin"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: "3"; Flags: uninsdeletekey
Root: HKLM; Subkey: "Software\Microsoft\Office\Excel\Addins\ExcelAiAddin"; ValueType: string; ValueName: "Description"; ValueData: "ExcelAiAddin"
Root: HKLM; Subkey: "Software\Microsoft\Office\Excel\Addins\ExcelAiAddin"; ValueType: string; ValueName: "FriendlyName"; ValueData: "Excel Cowork"
Root: HKLM; Subkey: "Software\Microsoft\Office\Excel\Addins\ExcelAiAddin"; ValueType: string; ValueName: "Manifest"; ValueData: "{app}\ExcelAiAddin.vsto|vstolocal"
; Also register for the current user (HKCU overrides HKLM for this account).
Root: HKCU; Subkey: "Software\Microsoft\Office\Excel\Addins\ExcelAiAddin"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: "3"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Excel\Addins\ExcelAiAddin"; ValueType: string; ValueName: "Description"; ValueData: "ExcelAiAddin"
Root: HKCU; Subkey: "Software\Microsoft\Office\Excel\Addins\ExcelAiAddin"; ValueType: string; ValueName: "FriendlyName"; ValueData: "Excel Cowork"
Root: HKCU; Subkey: "Software\Microsoft\Office\Excel\Addins\ExcelAiAddin"; ValueType: string; ValueName: "Manifest"; ValueData: "{app}\ExcelAiAddin.vsto|vstolocal"

[Icons]
Name: "{group}\FlashAV Home"; Filename: "{#=Url}"
Name: "{commondesktop}\Excel Cowork"; Filename: "{app}\ExcelAiAddin.vsto"; Tasks: desktopicon

[UninstallDelete]
Type: filesandordirs; Name: "{app}"

[Code]
// ---------------------------------------------------------------- prerequisites
function URLDownloadToFile(Unused: Cardinal; const URL: string;
  const FileName: string; Reserved: Cardinal; Reserved2: Cardinal): Integer;
  external 'URLDownloadToFileW@urlmon.dll stdcall';

// The add-in targets 64-bit Excel, which needs the 64-bit WebView2 Runtime.
function IsWebView2Installed: Boolean;
var
  P: String;
begin
  Result := RegQueryStringValue(HKLM, 'SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}', 'pv', P)
         or RegQueryStringValue(HKCU, 'Software\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}', 'pv', P);
end;

function IsDotNet48Installed: Boolean;
var
  Release: Cardinal;
begin
  Result := RegQueryDWordValue(HKLM, 'SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full', 'Release', Release)
    and (Release >= 528040);
end;

function IsVstoRuntimeInstalled: Boolean;
begin
  Result := RegKeyExists(HKLM, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4R')
    or RegKeyExists(HKLM, 'SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4R');
end;

// Downloads and silently installs the Evergreen WebView2 Runtime.
function DownloadAndInstallWebView2: Boolean;
var
  Tmp: String;
  ResultCode: Integer;
begin
  Result := False;
  Tmp := GetTempDir + 'WebView2Setup.exe';
  if URLDownloadToFile(0, '{#=WebView2Setup}', Tmp, 0, 0) <> 0 then
  begin
    MsgBox('Failed to download the WebView2 Runtime.', mbError, MB_OK);
    Exit;
  end;
  if Exec(Tmp, '--silent --install', '', SW_SHOW, ewWaitUntilTerminated, ResultCode) and (ResultCode = 0) then
    Result := True
  else
    MsgBox('WebView2 Runtime installation failed. Please install it manually from '
      + 'https://developer.microsoft.com/microsoft-edge/webview2/', mbError, MB_OK);
end;

procedure InitializeWizard;
begin
  if not IsDotNet48Installed then
    MsgBox('This add-in requires Microsoft .NET Framework 4.8. Please install it before continuing.',
      mbInformation, MB_OK);
  if not IsVstoRuntimeInstalled then
    MsgBox('This add-in requires the Microsoft Visual Studio Tools for Office (VSTO) Runtime. '
      + 'It is normally included with Microsoft Office; if Excel does not load the add-in, '
      + 'install "vstor_redist" from Microsoft.', mbInformation, MB_OK);
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if (CurStep = ssPostInstall) and not IsWebView2Installed then
    MsgBox('Microsoft Edge WebView2 Runtime is required for the chat panel. It will now be downloaded and installed.',
      mbInformation, MB_OK);
end;

function NextButtonClick(CurPageID: Integer): Boolean;
begin
  Result := True;
  if (CurPageID = wpReady) and not IsWebView2Installed then
    DownloadAndInstallWebView2;
end;
