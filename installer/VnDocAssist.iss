; =============================================================================
; Inno Setup 6/7 Script - Bộ cài đặt 1 file duy nhất: V-docx_Setup.exe
; Cài đặt Word Add-in "V-docx" (NĐ 30/2020/NĐ-CP & HD 05-HD/VPTW)
; Bản quyền © 2026 thuộc về Nguyễn Hoàng Vương — UBKT Đảng ủy xã Hàm Thạnh, tỉnh Lâm Đồng
; Không yêu cầu quyền Administrator (cài theo người dùng hiện tại).
; =============================================================================

#define MyAppName "V-docx"
#define MyAppVersion "1.6.0"
#define MyAppPublisher "Nguyễn Hoàng Vương — Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh, tỉnh Lâm Đồng"
#define AddInKey "VnDocAssist.WordAddIn"

[Setup]
AppId={{8E92D6C0-43B8-4A51-9C24-7F3D1E55A9B2}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
VersionInfoVersion={#MyAppVersion}.0
VersionInfoProductVersion={#MyAppVersion}.0
AppPublisher={#MyAppPublisher}
DefaultDirName={localappdata}\VnDocAssist
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir=..\dist
OutputBaseFilename=V-docx_Setup
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
CloseApplications=yes
RestartApplications=no
UninstallDisplayName={#MyAppName} (v{#MyAppVersion})

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Messages]
WelcomeLabel1=Chào mừng đến với trình cài đặt {#MyAppName} (v{#MyAppVersion})
WelcomeLabel2=Add-in Microsoft Word hỗ trợ soạn thảo, chuẩn hóa văn bản hành chính (NĐ 30/2020/NĐ-CP) & văn bản Đảng (05-HD/VPTW) hoàn toàn ngoại tuyến: tự nhận diện văn bản đã đánh sẵn, kiểm tra cập nhật phiên bản mới, kho 34 mẫu, dán sạch tách chữ dính PDF, chèn hình cố định, chuẩn hóa bảng biểu, chống rớt chữ ký, canh giãn dòng 18pt, tạo mục lục và soát lỗi theo ngữ cảnh.%n%nBản quyền © 2026 thuộc về Nguyễn Hoàng Vương%nĐơn vị công tác: Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh, tỉnh Lâm Đồng.%n%nVui lòng đóng Microsoft Word trước khi tiếp tục.
FinishedHeadingLabel=Cài đặt {#MyAppName} hoàn tất!
FinishedLabel=Add-in {#MyAppName} v{#MyAppVersion} đã sẵn sàng. Hãy mở Microsoft Word và chọn tab "V-docx" trên thanh công cụ Ribbon để sử dụng.

[Files]
; Toàn bộ file biên dịch Release của Add-in (DLL, VSTO, Manifest, Chứng chỉ .cer)
Source: "..\dist\staging\*"; DestDir: "{app}"; Excludes: "vstor_redist.exe"; Flags: ignoreversion recursesubdirs createallsubdirs
; Thành phần nền Microsoft VSTO Runtime (chỉ giải nén tạm & tự cài nếu máy đích chưa có, sau đó tự xóa)
Source: "..\dist\staging\vstor_redist.exe"; DestDir: "{tmp}"; Flags: ignoreversion deleteafterinstall skipifsourcedoesntexist
; Script tin cậy chứng chỉ và kích hoạt Add-in trong Word
Source: "Install-AddIn.ps1"; DestDir: "{app}"; Flags: ignoreversion

[Registry]
; Đăng ký Word VSTO Add-in cho người dùng hiện tại (hoạt động với cả Office 32-bit và 64-bit)
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\{#AddInKey}"; ValueType: string; ValueName: "FriendlyName"; ValueData: "V-docx"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\{#AddInKey}"; ValueType: string; ValueName: "Description"; ValueData: "V-docx v1.6.0 — Trợ lý soạn thảo, chuẩn hóa văn bản NĐ 30 & 05-HD/VPTW ngoại tuyến. Bản quyền © 2026 thuộc về Nguyễn Hoàng Vương — UBKT Đảng ủy xã Hàm Thạnh, tỉnh Lâm Đồng."; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\{#AddInKey}"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: 3; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\{#AddInKey}"; ValueType: string; ValueName: "Manifest"; ValueData: "file:///{app}\VnDocAssist.WordAddIn.vsto|vstolocal"; Flags: uninsdeletekey

[Run]
; 1) Tự động cài đặt VSTO Runtime ngoại tuyến nếu máy đích chưa có (chạy im lặng, không cần Internet)
Filename: "{tmp}\vstor_redist.exe"; Parameters: "/q /norestart"; StatusMsg: "Đang cài đặt thành phần nền Microsoft Office (VSTO Runtime) — vui lòng chờ 15-30 giây..."; Check: NeedsVstoRuntime; Flags: shellexec waituntilterminated
; 2) Tin cậy chứng chỉ ký số nội bộ & đưa V-docx vào danh sách luôn kích hoạt của Word
Filename: "powershell.exe"; Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\Install-AddIn.ps1"" -Action PostInstall -InstallDir ""{app}"""; StatusMsg: "Đang tin cậy chứng chỉ và kích hoạt tab V-docx trong Microsoft Word..."; Flags: runhidden waituntilterminated

[UninstallRun]
; Xóa đăng ký khi gỡ cài đặt (giữ lại cấu hình đơn vị tại %AppData%\VnDocAssist)
Filename: "powershell.exe"; Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\Install-AddIn.ps1"" -Action CleanRegistryOnly"; RunOnceId: "CleanVnDocAssistReg"; Flags: runhidden waituntilterminated

[Code]
function IsVstoRuntimeInstalled(): Boolean;
begin
  Result := RegKeyExists(HKLM, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4R') or
            RegKeyExists(HKLM, 'SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4R');
  if (not Result) and IsWin64 then
  begin
    Result := RegKeyExists(HKLM64, 'SOFTWARE\Microsoft\VSTO Runtime Setup\v4R');
  end;
end;

function NeedsVstoRuntime(): Boolean;
begin
  Result := (not IsVstoRuntimeInstalled()) and
            FileExists(ExpandConstant('{tmp}\vstor_redist.exe'));
end;

function HasDotNet48OrLater(): Boolean;
var
  ReleaseVal: Cardinal;
begin
  Result := RegQueryDWordValue(HKLM, 'SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full', 'Release', ReleaseVal) and
            (ReleaseVal >= 528040);
end;

function InitializeSetup(): Boolean;
begin
  Result := True;
  if not HasDotNet48OrLater() then
  begin
    MsgBox(
      'Máy tính này chưa có .NET Framework 4.8 (thường gặp trên Windows 7/8 cũ).' + #13#10 +
      'V-docx vẫn có thể tiếp tục cài đặt, nhưng bạn cần cài thêm .NET Framework 4.8 (Windows 10/11 đã tích hợp sẵn) để Word nạp được Add-in.',
      mbInformation, MB_OK);
  end;
end;
