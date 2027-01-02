; Inno Setup 6 installer script for complete HMS-ESUITE desktop productivity suite (including HMS-ECELL)
#define MyAppName "HMS-ESUITE"
#define MyAppVersion "0.1.11"
#define MyAppPublisher "HMS Engineering"
#define MyAppExeName "hms-esuite.exe"

[Setup]
AppId={{B9C3E182-7A14-4F9E-92C0-61E8F430C7D2}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
VersionInfoVersion=0.1.11.0
VersionInfoCompany={#MyAppPublisher}
VersionInfoDescription=HMS-ESUITE Office & PDF Productivity Suite Setup
VersionInfoProductName={#MyAppName}
VersionInfoProductVersion=0.1.11.0
VersionInfoCopyright=Copyright (C) 2026 HMS Engineering
DefaultDirName={autopf}\HMS-ESUITE
DefaultGroupName=HMS-ESUITE
AllowNoIcons=yes
DisableDirPage=no
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog commandline
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=..\dist
OutputBaseFilename=HMS-ESUITE-Setup-win64
SetupIconFile=..\resources\icons\hms_esuite.ico
WizardImageFile=..\resources\branding\wizard_sidebar.bmp
WizardSmallImageFile=..\resources\branding\wizard_small.bmp
UninstallDisplayIcon={app}\{#MyAppExeName}
Compression=lzma2/normal
SolidCompression=yes
WizardStyle=modern
ChangesAssociations=yes
#ifdef Signed
SignTool=hms
SignedUninstaller=yes
#endif

[Languages]
Name: "vietnamese"; MessagesFile: "languages\Vietnamese.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"
Name: "korean"; MessagesFile: "compiler:Languages\Korean.isl"

[CustomMessages]
vietnamese.GroupOsIntegration=Tích hợp hệ thống & Mạng LAN:
english.GroupOsIntegration=OS & Ecosystem Integration:
korean.GroupOsIntegration=OS 및 네트워크 통합:

vietnamese.GroupSignature=Chữ ký số:
english.GroupSignature=Digital signature:
korean.GroupSignature=디지털 서명:

vietnamese.TaskTrustCert=Tin chữ ký HMS trên máy này (cài chứng thư gốc "HMS Root - Hoang Minh Sang"; chỉ chọn trên máy của bạn hoặc của xưởng)
english.TaskTrustCert=Trust HMS signatures on this PC (installs the root certificate "HMS Root - Hoang Minh Sang")
korean.TaskTrustCert=이 PC에서 HMS 서명 신뢰 (루트 인증서 "HMS Root - Hoang Minh Sang" 설치)

vietnamese.GroupStorageMode=Chế độ lưu trữ:
english.GroupStorageMode=Storage Mode:
korean.GroupStorageMode=저장 모드:

vietnamese.TaskDesktopHub={cm:CreateDesktopIcon} (HMS-ESUITE Hub)
english.TaskDesktopHub={cm:CreateDesktopIcon} (HMS-ESUITE Hub)
korean.TaskDesktopHub={cm:CreateDesktopIcon} (HMS-ESUITE Hub)

vietnamese.TaskDesktopApps=Tạo biểu tượng Desktop cho cả 8 ứng dụng HMS-ESUITE
english.TaskDesktopApps=Create Desktop shortcuts for all 8 HMS-ESUITE applications
korean.TaskDesktopApps=8개 HMS-ESUITE 앱 모두 바탕 화면 바로 가기 만들기

vietnamese.TaskAssociateFiles=Đăng ký liên kết định dạng tệp Office & PDF (.docx, .xlsx, .pptx, .pdf, .eml, .hdb, .hpub, .hnote)
english.TaskAssociateFiles=Register Office & PDF file associations (.docx, .xlsx, .pptx, .pdf, .eml, .hdb, .hpub, .hnote)
korean.TaskAssociateFiles=Office 및 PDF 파일 연결 등록 (.docx, .xlsx, .pptx, .pdf, .eml, .hdb, .hpub, .hnote)

vietnamese.TaskRegisterCom=Đăng ký máy chủ tự động hóa Win32 COM (HMSExcel.Application)
english.TaskRegisterCom=Register HMSExcel.Application Win32 COM Automation server
korean.TaskRegisterCom=HMSExcel.Application Win32 COM 자동화 서버 등록

vietnamese.TaskLanFirewall=Cho phép đồng soạn thảo qua mạng LAN trong Windows Firewall (cần quyền Admin)
english.TaskLanFirewall=Allow Multi-PC LAN Co-Editing through Windows Firewall (requires Admin)
korean.TaskLanFirewall=Windows 방화벽에서 다중 PC LAN 공동 편집 허용 (관리자 권한 필요)

vietnamese.TaskPortableMarker=Sử dụng chế độ Di động (tạo dấu .portable -> thư mục ./Data)
english.TaskPortableMarker=Use Portable storage (.portable marker -> ./Data)
korean.TaskPortableMarker=포터블 저장 모드 사용 (.portable 마커 -> ./Data)

vietnamese.MenuEdoc=HMS-EDOC (Soạn thảo văn bản)
english.MenuEdoc=HMS-EDOC (Word Processing)
korean.MenuEdoc=HMS-EDOC (문서 작성)

vietnamese.MenuEcell=HMS-ECELL (Bảng tính)
english.MenuEcell=HMS-ECELL (Spreadsheets)
korean.MenuEcell=HMS-ECELL (스프레드시트)

vietnamese.MenuEshow=HMS-ESHOW (Trình chiếu)
english.MenuEshow=HMS-ESHOW (Presentations)
korean.MenuEshow=HMS-ESHOW (프레젠테이션)

vietnamese.MenuEmail=HMS-EMAIL (Email & Lịch)
english.MenuEmail=HMS-EMAIL (Mail & Calendar)
korean.MenuEmail=HMS-EMAIL (메일 및 일정)

vietnamese.MenuEdata=HMS-EDATA (Cơ sở dữ liệu)
english.MenuEdata=HMS-EDATA (Database)
korean.MenuEdata=HMS-EDATA (데이터베이스)

vietnamese.MenuEprint=HMS-EPRINT (Chế bản & In ấn)
english.MenuEprint=HMS-EPRINT (Desktop Publishing)
korean.MenuEprint=HMS-EPRINT (전자 출판)

vietnamese.MenuEnote=HMS-ENOTE (Ghi chú)
english.MenuEnote=HMS-ENOTE (Notes & Ink)
korean.MenuEnote=HMS-ENOTE (메모 및 필기)

vietnamese.MenuEpdf=HMS-EPDF (Đọc & Chỉnh sửa PDF)
english.MenuEpdf=HMS-EPDF (PDF Reader & Editor)
korean.MenuEpdf=HMS-EPDF (PDF 뷰어 및 편집)

[Tasks]
Name: "desktopicon"; Description: "{cm:TaskDesktopHub}"; GroupDescription: "{cm:AdditionalIcons}"
Name: "desktopapps"; Description: "{cm:TaskDesktopApps}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked
Name: "associatefiles"; Description: "{cm:TaskAssociateFiles}"; GroupDescription: "{cm:GroupOsIntegration}"
Name: "registercom"; Description: "{cm:TaskRegisterCom}"; GroupDescription: "{cm:GroupOsIntegration}"
Name: "lanfirewall"; Description: "{cm:TaskLanFirewall}"; GroupDescription: "{cm:GroupOsIntegration}"
Name: "portablemarker"; Description: "{cm:TaskPortableMarker}"; GroupDescription: "{cm:GroupStorageMode}"; Flags: unchecked
#ifdef Signed
; Strangers download this installer: trusting a new root certificate is their own decision, so it is off at first.
Name: "trustcert"; Description: "{cm:TaskTrustCert}"; GroupDescription: "{cm:GroupSignature}"; Check: IsAdminInstallMode; Flags: unchecked
#endif

[Files]
Source: "..\dist\hms-esuite-win64\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\HMS-ESUITE Hub"; Filename: "{app}\hms-esuite.exe"
Name: "{group}\{cm:MenuEdoc}"; Filename: "{app}\hms-edoc.exe"
Name: "{group}\{cm:MenuEcell}"; Filename: "{app}\ecell\hms-ecell.exe"
Name: "{group}\{cm:MenuEshow}"; Filename: "{app}\hms-eshow.exe"
Name: "{group}\{cm:MenuEmail}"; Filename: "{app}\hms-email.exe"
Name: "{group}\{cm:MenuEdata}"; Filename: "{app}\hms-edata.exe"
Name: "{group}\{cm:MenuEprint}"; Filename: "{app}\hms-eprint.exe"
Name: "{group}\{cm:MenuEnote}"; Filename: "{app}\hms-enote.exe"
Name: "{group}\{cm:MenuEpdf}"; Filename: "{app}\hms-epdf.exe"
Name: "{group}\{cm:UninstallProgram,{#MyAppName}}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\HMS-ESUITE"; Filename: "{app}\hms-esuite.exe"; Tasks: desktopicon
Name: "{autodesktop}\HMS-EDOC"; Filename: "{app}\hms-edoc.exe"; Tasks: desktopapps
Name: "{autodesktop}\HMS-ECELL"; Filename: "{app}\ecell\hms-ecell.exe"; Tasks: desktopapps
Name: "{autodesktop}\HMS-ESHOW"; Filename: "{app}\hms-eshow.exe"; Tasks: desktopapps
Name: "{autodesktop}\HMS-EMAIL"; Filename: "{app}\hms-email.exe"; Tasks: desktopapps
Name: "{autodesktop}\HMS-EDATA"; Filename: "{app}\hms-edata.exe"; Tasks: desktopapps
Name: "{autodesktop}\HMS-EPRINT"; Filename: "{app}\hms-eprint.exe"; Tasks: desktopapps
Name: "{autodesktop}\HMS-ENOTE"; Filename: "{app}\hms-enote.exe"; Tasks: desktopapps
Name: "{autodesktop}\HMS-EPDF"; Filename: "{app}\hms-epdf.exe"; Tasks: desktopapps

[Run]
#ifdef Signed
; This certificate can only vouch for software. It stays after an uninstall because other HMS programs use it too.
Filename: "{sys}\certutil.exe"; Parameters: "-f -addstore Root ""{app}\_internal\resources\hms-root.cer"""; Tasks: trustcert; Check: IsAdminInstallMode; Flags: runhidden waituntilterminated
#endif
Filename: "{app}\hms-esuite.exe"; Parameters: "--register-files"; Tasks: associatefiles; Check: not IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{app}\hms-esuite.exe"; Parameters: "--register-files --all-users"; Tasks: associatefiles; Check: IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{app}\ecell\hms-ecell.exe"; Parameters: "--register-files"; Tasks: associatefiles; Check: not IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{app}\ecell\hms-ecell.exe"; Parameters: "--register-files --all-users"; Tasks: associatefiles; Check: IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{app}\ecell\hms-ecell.exe"; Parameters: "--register-com"; Tasks: registercom; Check: not IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{app}\ecell\hms-ecell.exe"; Parameters: "--register-com --all-users"; Tasks: registercom; Check: IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall add rule name=""HMS-EDOC LAN Co-Edit"" dir=in action=allow program=""{app}\hms-edoc.exe"" enable=yes profile=any"; Tasks: lanfirewall; Check: IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall add rule name=""HMS-ESHOW LAN Co-Edit"" dir=in action=allow program=""{app}\hms-eshow.exe"" enable=yes profile=any"; Tasks: lanfirewall; Check: IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall add rule name=""HMS-EDATA LAN Co-Edit"" dir=in action=allow program=""{app}\hms-edata.exe"" enable=yes profile=any"; Tasks: lanfirewall; Check: IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall add rule name=""HMS-EPRINT LAN Co-Edit"" dir=in action=allow program=""{app}\hms-eprint.exe"" enable=yes profile=any"; Tasks: lanfirewall; Check: IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall add rule name=""HMS-ENOTE LAN Co-Edit"" dir=in action=allow program=""{app}\hms-enote.exe"" enable=yes profile=any"; Tasks: lanfirewall; Check: IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall add rule name=""HMS-ECELL LAN Co-Edit"" dir=in action=allow program=""{app}\ecell\hms-ecell.exe"" enable=yes profile=any"; Tasks: lanfirewall; Check: IsAdminInstallMode; Flags: runhidden waituntilterminated
Filename: "{sys}\cmd.exe"; Parameters: "/c type nul > ""{app}\.portable"" & type nul > ""{app}\ecell\.portable"""; Tasks: portablemarker; Flags: runhidden waituntilterminated
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
Type: files; Name: "{app}\.portable"
Type: files; Name: "{app}\ecell\.portable"

[UninstallRun]
Filename: "{app}\ecell\hms-ecell.exe"; Parameters: "--unregister-com"; Check: not IsAdminInstallMode; RunOnceId: "UnregisterEcellComUser"; Flags: runhidden waituntilterminated
Filename: "{app}\ecell\hms-ecell.exe"; Parameters: "--unregister-com --all-users"; Check: IsAdminInstallMode; RunOnceId: "UnregisterEcellComMachine"; Flags: runhidden waituntilterminated
Filename: "{app}\ecell\hms-ecell.exe"; Parameters: "--unregister-files"; Check: not IsAdminInstallMode; RunOnceId: "UnregisterEcellFilesUser"; Flags: runhidden waituntilterminated
Filename: "{app}\ecell\hms-ecell.exe"; Parameters: "--unregister-files --all-users"; Check: IsAdminInstallMode; RunOnceId: "UnregisterEcellFilesMachine"; Flags: runhidden waituntilterminated
Filename: "{app}\hms-esuite.exe"; Parameters: "--unregister-files"; Check: not IsAdminInstallMode; RunOnceId: "UnregisterOfficeFilesUser"; Flags: runhidden waituntilterminated
Filename: "{app}\hms-esuite.exe"; Parameters: "--unregister-files --all-users"; Check: IsAdminInstallMode; RunOnceId: "UnregisterOfficeFilesMachine"; Flags: runhidden waituntilterminated
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall delete rule name=""HMS-EDOC LAN Co-Edit"""; Check: IsAdminInstallMode; RunOnceId: "RmFwEdoc"; Flags: runhidden waituntilterminated
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall delete rule name=""HMS-ESHOW LAN Co-Edit"""; Check: IsAdminInstallMode; RunOnceId: "RmFwEshow"; Flags: runhidden waituntilterminated
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall delete rule name=""HMS-EDATA LAN Co-Edit"""; Check: IsAdminInstallMode; RunOnceId: "RmFwEdata"; Flags: runhidden waituntilterminated
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall delete rule name=""HMS-EPRINT LAN Co-Edit"""; Check: IsAdminInstallMode; RunOnceId: "RmFwEprint"; Flags: runhidden waituntilterminated
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall delete rule name=""HMS-ENOTE LAN Co-Edit"""; Check: IsAdminInstallMode; RunOnceId: "RmFwEnote"; Flags: runhidden waituntilterminated
Filename: "{sys}\netsh.exe"; Parameters: "advfirewall firewall delete rule name=""HMS-ECELL LAN Co-Edit"""; Check: IsAdminInstallMode; RunOnceId: "RmFwEcell"; Flags: runhidden waituntilterminated
