; Inno Setup 6 installer script for HMS-ECELL Windows x64
#define MyAppName "HMS-ECELL"
#define MyAppVersion "0.1.10"
#define MyAppPublisher "HMS Engineering"
#define MyAppExeName "hms-ecell.exe"

[Setup]
AppId={{8D4F62C3-2E4D-4E5A-9B01-7A42F911C0A1}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
VersionInfoVersion=0.1.10.0
VersionInfoCompany={#MyAppPublisher}
VersionInfoDescription=HMS-ECELL Spreadsheet Engine Setup
VersionInfoProductName={#MyAppName}
VersionInfoProductVersion=0.1.10.0
VersionInfoCopyright=Copyright (C) 2026 HMS Engineering
DefaultDirName={autopf}\HMS-ECELL
DefaultGroupName=HMS-ECELL
AllowNoIcons=yes
DisableDirPage=no
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog commandline
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=..\dist
OutputBaseFilename=HMS-ECELL-Setup-win64
SetupIconFile=..\resources\icons\hms_ecell.ico
WizardImageFile=..\resources\branding\wizard_sidebar.bmp
WizardSmallImageFile=..\resources\branding\wizard_small.bmp
UninstallDisplayIcon={app}\{#MyAppExeName}
Compression=lzma2/normal
SolidCompression=yes
WizardStyle=modern
ChangesAssociations=yes

[Languages]
Name: "vietnamese"; MessagesFile: "languages\Vietnamese.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"
Name: "korean"; MessagesFile: "compiler:Languages\Korean.isl"

[CustomMessages]
vietnamese.GroupOsIntegration=Tích hợp hệ thống & Mạng LAN:
english.GroupOsIntegration=OS & Ecosystem Integration:
korean.GroupOsIntegration=OS 및 네트워크 통합:

vietnamese.GroupStorageMode=Chế độ lưu trữ:
english.GroupStorageMode=Storage Mode:
korean.GroupStorageMode=저장 모드:

vietnamese.TaskAssociateFiles=Đăng ký liên kết định dạng bảng tính (.xlsx, .xlsm, .xltx, .xltm, .xlsb, .xls, .ods, .csv)
english.TaskAssociateFiles=Register spreadsheet file associations (.xlsx, .xlsm, .xltx, .xltm, .xlsb, .xls, .ods, .csv)
korean.TaskAssociateFiles=스프레드시트 파일 연결 등록 (.xlsx, .xlsm, .xltx, .xltm, .xlsb, .xls, .ods, .csv)

vietnamese.TaskRegisterCom=Đăng ký máy chủ tự động hóa Win32 COM (HMSExcel.Application)
english.TaskRegisterCom=Register HMSExcel.Application Win32 COM Automation server
korean.TaskRegisterCom=HMSExcel.Application Win32 COM 자동화 서버 등록

vietnamese.TaskLanFirewall=Cho phép HMS-ECELL đồng soạn thảo qua LAN trong Windows Firewall (cần quyền Admin)
english.TaskLanFirewall=Allow HMS-ECELL Multi-PC LAN Co-Editing through Windows Firewall (requires Admin)
korean.TaskLanFirewall=Windows 방화벽에서 HMS-ECELL 다중 PC LAN 공동 편집 허용 (관리자 권한 필요)

vietnamese.TaskPortableMarker=Sử dụng chế độ Di động (tạo dấu .portable -> thư mục ./portable_data)
english.TaskPortableMarker=Use Portable folder storage (.portable marker -> ./portable_data)
korean.TaskPortableMarker=포터블 저장 모드 사용 (.portable 마커 -> ./portable_data)

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"
Name: "associatefiles"; Description: "{cm:TaskAssociateFiles}"; GroupDescription: "{cm:GroupOsIntegration}"
Name: "registercom"; Description: "{cm:TaskRegisterCom}"; GroupDescription: "{cm:GroupOsIntegration}"
Name: "lanfirewall"; Description: "{cm:TaskLanFirewall}"; GroupDescription: "{cm:GroupOsIntegration}"
Name: "portablemarker"; Description: "{cm:TaskPortableMarker}"; GroupDescription: "{cm:GroupStorageMode}"; Flags: unchecked

[Files]
Source: "..\dist\hms-ecell-windows-x64\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\{cm:UninstallProgram,{#MyAppName}}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Parameters: "--register-files"; Tasks: associatefiles; Check: not IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{app}\{#MyAppExeName}"; Parameters: "--register-files --all-users"; Tasks: associatefiles; Check: IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{app}\{#MyAppExeName}"; Parameters: "--register-com"; Tasks: registercom; Check: not IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{app}\{#MyAppExeName}"; Parameters: "--register-com --all-users"; Tasks: registercom; Check: IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall add rule name=""HMS-ECELL LAN Co-Edit"" dir=in action=allow program=""{app}\{#MyAppExeName}"" enable=yes profile=any"; Tasks: lanfirewall; Check: IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{sys}\cmd.exe"; Parameters: "/c type nul > ""{app}\.portable"""; Tasks: portablemarker; Flags: runhidden waituntilterminated
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
Type: files; Name: "{app}\.portable"

[UninstallRun]
Filename: "{app}\{#MyAppExeName}"; Parameters: "--unregister-com"; Check: not IsAdminInstallMode; RunOnceId: "UnregisterComUser"; Flags: runhidden waituntilterminated
Filename: "{app}\{#MyAppExeName}"; Parameters: "--unregister-com --all-users"; Check: IsAdminInstallMode; RunOnceId: "UnregisterComMachine"; Flags: runhidden waituntilterminated
Filename: "{app}\{#MyAppExeName}"; Parameters: "--unregister-files"; Check: not IsAdminInstallMode; RunOnceId: "UnregisterFilesUser"; Flags: runhidden waituntilterminated
Filename: "{app}\{#MyAppExeName}"; Parameters: "--unregister-files --all-users"; Check: IsAdminInstallMode; RunOnceId: "UnregisterFilesMachine"; Flags: runhidden waituntilterminated
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall delete rule name=""HMS-ECELL LAN Co-Edit"""; Check: IsAdminInstallMode; RunOnceId: "RemoveLanFirewall"; Flags: runhidden waituntilterminated
