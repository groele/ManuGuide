; Optional wizard. Use the already signed installer for all file, upgrade,
; rollback and registration operations. Never create a second add-in identity.
#define Payload "ManuscriptGuide_Setup_v1.3.1.exe"
#define ProductVersion GetVersionNumbersString("dist\" + Payload)
[Setup]
AppName=ManuCheck
AppVersion={#ProductVersion}
AppPublisher=ManuGuide
PrivilegesRequired=lowest
CreateAppDir=no
Uninstallable=no
OutputDir=dist
OutputBaseFilename=ManuCheck_Wizard_{#ProductVersion}
WizardStyle=modern
[Files]
Source: "dist\{#Payload}"; Flags: dontcopy
[Code]
function PrepareToInstall(var NeedsRestart: Boolean): String;
var
  ExitCode: Integer;
begin
  Result := '';
  ExtractTemporaryFile('{#Payload}');
  if not Exec(ExpandConstant('{tmp}\{#Payload}'), '/install', '', SW_HIDE, ewWaitUntilTerminated, ExitCode) or (ExitCode <> 0) then
    Result := '未完成安装。请关闭 Word，直接运行原始安装包以查看详细信息。';
end;
