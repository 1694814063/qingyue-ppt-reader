; 轻阅 · PPT 阅读器 —— Inno Setup 安装程序脚本
; 用 ISCC 编译：ISCC.exe 安装程序.iss
; 产物：dist\轻阅-v3.2.0-安装程序.exe
; 装到 %LOCALAPPDATA%\Programs\轻阅，不需要管理员权限。

#define MyAppName "轻阅"
#define MyAppFull "轻阅 · PPT 阅读器"
#define MyAppVersion "3.2.0"
#define MyAppExe "轻阅.exe"
#define MySourceDir "dist\轻阅"

[Setup]
AppId={{7F3C1E42-9B6D-4C58-A2E1-5D0B7A9C3F60}
AppName={#MyAppFull}
AppVersion={#MyAppVersion}
AppVerName={#MyAppFull} {#MyAppVersion}
AppPublisher=1694814063
AppPublisherURL=https://github.com/1694814063/qingyue-ppt-reader
AppSupportURL=https://github.com/1694814063/qingyue-ppt-reader/issues
AppUpdatesURL=https://github.com/1694814063/qingyue-ppt-reader
VersionInfoVersion={#MyAppVersion}
DefaultDirName={localappdata}\Programs\{#MyAppName}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir=dist
OutputBaseFilename=qingyue-v{#MyAppVersion}-setup
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
UninstallDisplayIcon={app}\{#MyAppExe}
UninstallDisplayName={#MyAppFull}
LicenseFile=LICENSE
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
ShowLanguageDialog=no

[Languages]
Name: "zh"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "在桌面创建快捷方式"; GroupDescription: "附加任务："; Flags: unchecked

[Files]
Source: "{#MySourceDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "THIRD-PARTY-NOTICES.txt"; DestDir: "{app}"; Flags: ignoreversion
Source: "README.md"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppFull}"; Filename: "{app}\{#MyAppExe}"
Name: "{group}\使用说明"; Filename: "{app}\README.md"
Name: "{group}\卸载 {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppFull}"; Filename: "{app}\{#MyAppExe}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExe}"; Description: "现在启动 {#MyAppFull}"; Flags: nowait postinstall skipifsilent
