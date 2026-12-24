; Inno Setup Script for Manuscript Guide Word VSTO Add-In

#define MyAppName "Manuscript guide"
#define MyAppVersion "1.2.0"
#define MyAppPublisher "ManuGuide"
#define MyAppExeName "Manuscript guide.vsto"
#define AddInRegKey "Software\Microsoft\Office\Word\Addins\Manuscript_guide"

[Setup]
AppId={{D814B2C3-9549-4280-ADB5-D75CA7FEB18B}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={userappdata}\ManuscriptGuide
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
OutputDir=dist
OutputBaseFilename=ManuscriptGuide_Setup_v{#MyAppVersion}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=lowest
UninstallDisplayIcon={app}\{#MyAppExeName}

[Languages]
Name: "chinesesimplified"; MessagesFile: "compiler:Default.isl"

[Files]
Source: "bin\Release\Manuscript guide.dll"; DestDir: "{app}"; Flags: ignoreversion
Source: "bin\Release\Manuscript guide.vsto"; DestDir: "{app}"; Flags: ignoreversion
Source: "bin\Release\Manuscript guide.dll.manifest"; DestDir: "{app}"; Flags: ignoreversion
Source: "bin\Release\Microsoft.Office.Tools.Common.v4.0.Utilities.dll"; DestDir: "{app}"; Flags: ignoreversion

[Registry]
Root: HKCU; Subkey: "{#AddInRegKey}"; ValueType: string; ValueName: "FriendlyName"; ValueData: "{#MyAppName}"; Flags: uninsdeletekey
Root: HKCU; Subkey: "{#AddInRegKey}"; ValueType: string; ValueName: "Description"; ValueData: "Word 论文写作辅助插件"; Flags: uninsdeletekey
Root: HKCU; Subkey: "{#AddInRegKey}"; ValueType: string; ValueName: "Manifest"; ValueData: "file:///{app}\Manuscript guide.vsto|vstolocal"; Flags: uninsdeletekey
Root: HKCU; Subkey: "{#AddInRegKey}"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: 3; Flags: uninsdeletekey

[Code]
function InitializeSetup(): Boolean;
begin
  Result := True;
  if CheckForMutexes('WINWORD') then
  begin
    MsgBox('检测到 Microsoft Word 正在运行。为了顺利安装插件，请先关闭 Word 后再继续安装。', mbInformation, MB_OK);
  end;
end;

function InitializeUninstall(): Boolean;
begin
  Result := True;
  if CheckForMutexes('WINWORD') then
  begin
    MsgBox('检测到 Microsoft Word 正在运行。在卸载插件之前，请先关闭 Word。', mbInformation, MB_OK);
  end;
end;
