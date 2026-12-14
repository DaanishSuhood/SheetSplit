; SheetSplit installer (Inno Setup 6). Build it with .\publish.ps1, which compiles the app first and passes the
; version from SheetSplit.ahk:  ISCC /DAppVersion=1.2.3 installer\SheetSplit.iss

#ifndef AppVersion
  #define AppVersion "0.0.0"
#endif
#define AppName "SheetSplit"
#define AppExe "SheetSplit.exe"
#define AppDescription "Split an Excel workbook into one file per tab, or one sheet into blocks of rows"

[Setup]
; Never change AppId: it is how later versions find and upgrade this install, and SheetSplit.ahk reads
; it to tell an installed copy from a portable one.
AppId={{20E91F67-5917-46A7-A9A1-993F7B13D551}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher={#AppName}
AppPublisherURL=https://github.com/DaanishSuhood/SheetSplit
AppSupportURL=https://github.com/DaanishSuhood/SheetSplit/issues
AppUpdatesURL=https://github.com/DaanishSuhood/SheetSplit/releases/latest
VersionInfoVersion={#AppVersion}
VersionInfoDescription={#AppName} Setup
DefaultDirName={autopf}\{#AppName}
DisableProgramGroupPage=yes
; SheetSplit writes nothing beside its exe, but is installed the same way as the other apps so it can update itself.
; It is installed per user, so {autopf} is %LOCALAPPDATA%\Programs and Setup needs no UAC prompt; the
; in-app updater runs this same installer silently.
PrivilegesRequired=lowest
; The exe is built on the 64-bit AutoHotkey interpreter.
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0
SetupIconFile=..\SheetSplit.ico
UninstallDisplayIcon={app}\{#AppExe}
UninstallDisplayName={#AppName}
WizardStyle=modern
Compression=lzma2/ultra64
SolidCompression=yes
; Close a running copy when upgrading; don't relaunch it afterwards (the finish page offers that).
CloseApplications=yes
RestartApplications=no
OutputDir=..\artifacts\installer
OutputBaseFilename={#AppName}-Setup-{#AppVersion}

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
; Both ticked by default. Start menu first: it is the one most people want.
Name: "startmenuicon"; Description: "Create a &Start menu shortcut"; GroupDescription: "{cm:AdditionalIcons}"
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "..\artifacts\publish\{#AppExe}"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\LICENSE"; DestDir: "{app}"; DestName: "LICENSE.txt"; Flags: ignoreversion
Source: "..\THIRD-PARTY-NOTICES.txt"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\{#AppName}"; Filename: "{app}\{#AppExe}"; Comment: "{#AppDescription}"; Tasks: startmenuicon
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; Comment: "{#AppDescription}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#AppExe}"; Description: "{cm:LaunchProgram,{#AppName}}"; Flags: nowait postinstall skipifsilent
