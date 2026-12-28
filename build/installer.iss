; Inno Setup script — 思佳财务咨询公司 · 报表合并工具
; Built by .github/workflows/build.yml after PyInstaller produces dist\SijiaMerge\.

#define AppName "思佳财务合并工具"
#define AppPublisher "思佳财务咨询公司"
#define AppExeName "SijiaMerge.exe"
#ifndef AppVersion
  #define AppVersion "0.1.0"
#endif

[Setup]
AppId={{8E4C1F2A-6B77-4D3E-9A15-2C0F7B5E9D41}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher={#AppPublisher}
DefaultDirName={autopf}\SijiaMerge
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
OutputDir=Output
OutputBaseFilename=思佳财务合并工具_安装程序_v{#AppVersion}
SetupIconFile=app.ico
UninstallDisplayIcon={app}\{#AppExeName}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
; Per-user install needs no admin rights — Lily may not have them.
PrivilegesRequiredOverridesAllowed=dialog
ArchitecturesInstallIn64BitMode=x64compatible

[Languages]
; ChineseSimplified.isl is an official Inno Setup translation, but the compiler's Languages
; folder on a CI runner does not necessarily contain it — the GitHub Action's install ships
; only a subset, and the build failed on exactly this. The file is vendored under
; build/Languages/ so the installer's Chinese wizard never depends on the runner's contents.
Name: "chinese"; MessagesFile: "Languages\ChineseSimplified.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "..\dist\SijiaMerge\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "安装说明.txt"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\{#AppExeName}"
Name: "{group}\使用说明"; Filename: "{app}\安装说明.txt"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#AppExeName}"; Description: "{cm:LaunchProgram,{#AppName}}"; Flags: nowait postinstall skipifsilent
