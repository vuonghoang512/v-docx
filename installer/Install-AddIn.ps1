<#
.SYNOPSIS
    Script cài đặt / kích hoạt / gỡ cài đặt 1 chạm cho Word Add-in V-docx (tương thích mọi máy Windows khác).
.DESCRIPTION
    Khắc phục triệt để các nguyên nhân khiến VSTO Add-in chạy được trên máy biên dịch nhưng không chạy trên máy khác:
    1) Ghi trực tiếp khóa tin cậy chính thức VSTO User Inclusion List (HKCU\Software\Microsoft\VSTO\Security\Inclusion)
       với Url + PublicKey (KHÔNG bao giờ hiện hộp thoại Root CA ẩn gây treo cài đặt).
    2) Tin cậy chứng chỉ trong TrustedPublisher (không popup) và LocalMachine\Root nếu đang có quyền Admin.
    3) Ghi đường dẫn Manifest đúng chuẩn RFC URI (chạy chuẩn kể cả khi tên tài khoản Windows có dấu cách hoặc dấu tiếng Việt).
    4) Tự động gỡ bỏ trạng thái bị Word vô hiệu hóa (DisabledItems) và đưa V-docx vào DoNotDisableAddinList.
    5) Tự động cài VSTO Runtime ngoại tuyến (vstor_redist.exe) nếu máy đích chưa có.
#>
param(
    [ValidateSet("Install", "Uninstall", "TrustCertificateOnly", "PostInstall", "CleanRegistryOnly")]
    [string]$Action = "Install",
    [string]$SourceDir = "",
    [string]$InstallDir = (Join-Path $env:LOCALAPPDATA "VnDocAssist")
)

$ErrorActionPreference = "Stop"
$AddInKeyName = "VnDocAssist.WordAddIn"
$AddInRegPath = "HKCU:\Software\Microsoft\Office\Word\Addins\$AddInKeyName"
$InclusionGuid = "8e92d6c0-43b8-4a51-9c24-7f3d1e55a9b2"
$InclusionRegPath = "HKCU:\Software\Microsoft\VSTO\Security\Inclusion\$InclusionGuid"

if ([string]::IsNullOrWhiteSpace($SourceDir)) {
    $SourceDir = $PSScriptRoot
}
$SourceDir = $SourceDir.Trim().Trim('"').TrimEnd('\')
$InstallDir = $InstallDir.Trim().Trim('"').TrimEnd('\')

function Test-IsAdministrator {
    try {
        $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
        $principal = New-Object Security.Principal.WindowsPrincipal($identity)
        return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    }
    catch {
        return $false
    }
}

function Get-VstoPublicKeyXml {
    param([string]$Folder)

    # Cách 1 (Ưu tiên & 100% ổn định trên mọi Windows): Trích xuất trực tiếp <RSAKeyValue> từ chữ ký XML trong VnDocAssist.WordAddIn.vsto
    $vstoPath = Join-Path $Folder "VnDocAssist.WordAddIn.vsto"
    if (Test-Path -LiteralPath $vstoPath) {
        try {
            $raw = [System.IO.File]::ReadAllText($vstoPath, [System.Text.Encoding]::UTF8)
            $m = [regex]::Match($raw, "<RSAKeyValue>.*?</RSAKeyValue>", [System.Text.RegularExpressions.RegexOptions]::Singleline)
            if ($m.Success) {
                return ($m.Value -replace "\s+", "")
            }
        }
        catch {
            # Thử cách 2 bên dưới
        }
    }

    # Cách 2 (Dự phòng tương thích cả RSACng và RSACryptoServiceProvider trên .NET 4.8)
    $cerPath = Join-Path $Folder "VnDocAssist_Public.cer"
    if (Test-Path -LiteralPath $cerPath) {
        try {
            $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($cerPath)
            $rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($cert)
            if ($rsa) {
                $p = $rsa.ExportParameters($false)
                $mod = [Convert]::ToBase64String($p.Modulus)
                $exp = [Convert]::ToBase64String($p.Exponent)
                return "<RSAKeyValue><Modulus>$mod</Modulus><Exponent>$exp</Exponent></RSAKeyValue>"
            }
        }
        catch {
            # Bỏ qua nếu không đọc được khóa công khai
        }
    }

    return $null
}

function Register-VstoInclusionTrust {
    param([string]$Folder)

    $vstoPath = Join-Path $Folder "VnDocAssist.WordAddIn.vsto"
    if (-not (Test-Path -LiteralPath $vstoPath)) {
        return $false
    }

    $publicKeyXml = Get-VstoPublicKeyXml -Folder $Folder
    if ([string]::IsNullOrWhiteSpace($publicKeyXml)) {
        return $false
    }

    $vstoUri = ([System.Uri]$vstoPath).AbsoluteUri

    # Xóa các mục Inclusion cũ trùng URL để tránh xung đột khi nâng cấp
    $parentPath = "HKCU:\Software\Microsoft\VSTO\Security\Inclusion"
    if (Test-Path $parentPath) {
        Get-ChildItem -Path $parentPath -ErrorAction SilentlyContinue | ForEach-Object {
            try {
                $existingUrl = (Get-ItemProperty -Path $_.PSPath -Name "Url" -ErrorAction SilentlyContinue).Url
                if ($existingUrl -and ($existingUrl -like "*VnDocAssist.WordAddIn.vsto*") -and ($_.PSChildName -ne $InclusionGuid)) {
                    Remove-Item -Path $_.PSPath -Recurse -Force -ErrorAction SilentlyContinue
                }
            }
            catch { }
        }
    }

    New-Item -Path $InclusionRegPath -Force | Out-Null
    Set-ItemProperty -Path $InclusionRegPath -Name "Url" -Value $vstoUri
    Set-ItemProperty -Path $InclusionRegPath -Name "PublicKey" -Value $publicKeyXml
    Write-Host "[OK] Da ghi danh sach tin cay chinh thuc VSTO Inclusion List (khong can hoi bao mat)." -ForegroundColor Green
    return $true
}

function Trust-AddInCertificate {
    param([string]$Folder)
    $cerPath = Join-Path $Folder "VnDocAssist_Public.cer"
    if (-not (Test-Path -LiteralPath $cerPath)) {
        return
    }

    try {
        $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($cerPath)

        # CurrentUser\TrustedPublisher KHÔNG BAO GIỜ hiện hộp thoại cảnh báo treo ngầm
        $pubStore = New-Object System.Security.Cryptography.X509Certificates.X509Store("TrustedPublisher", "CurrentUser")
        $pubStore.Open("ReadWrite")
        if (-not ($pubStore.Certificates | Where-Object { $_.Thumbprint -eq $cert.Thumbprint })) {
            $pubStore.Add($cert)
        }
        $pubStore.Close()

        # Chỉ nạp vào LocalMachine\Root & LocalMachine\TrustedPublisher khi đang có quyền Admin (không bao giờ hiện popup)
        # TUYỆT ĐỐI KHÔNG nạp vào CurrentUser\Root vì Windows sẽ bật hộp thoại modal ẩn gây treo khi chạy runhidden!
        if (Test-IsAdministrator) {
            foreach ($storeName in @("TrustedPublisher", "Root")) {
                $lmStore = New-Object System.Security.Cryptography.X509Certificates.X509Store($storeName, "LocalMachine")
                $lmStore.Open("ReadWrite")
                if (-not ($lmStore.Certificates | Where-Object { $_.Thumbprint -eq $cert.Thumbprint })) {
                    $lmStore.Add($cert)
                }
                $lmStore.Close()
            }
        }

        Write-Host "[OK] Da tin cay chung chi ky so V-docx." -ForegroundColor Green
    }
    catch {
        Write-Warning "Khong the nhap chung chi ($($_.Exception.Message)). Da co VSTO Inclusion List du phong."
    }
}

function Register-WordAddInRegistry {
    param([string]$Folder)

    $vstoInstalledPath = Join-Path $Folder "VnDocAssist.WordAddIn.vsto"
    # Dùng System.Uri.AbsoluteUri để mã hóa chuẩn dấu cách & dấu tiếng Việt trong tên người dùng Windows
    $manifestUri = ([System.Uri]$vstoInstalledPath).AbsoluteUri + "|vstolocal"

    New-Item -Path $AddInRegPath -Force | Out-Null
    Set-ItemProperty -Path $AddInRegPath -Name "FriendlyName" -Value "V-docx"
    Set-ItemProperty -Path $AddInRegPath -Name "Description" -Value "V-docx v1.7.0 — Trợ lý soạn thảo, chuẩn hóa văn bản NĐ 30 & 05-HD/VPTW ngoại tuyến. Bản quyền © 2026 thuộc về Nguyễn Hoàng Vương — UBKT Đảng ủy xã Hàm Thạnh, tỉnh Lâm Đồng."
    Set-ItemProperty -Path $AddInRegPath -Name "LoadBehavior" -Type DWord -Value 3
    Set-ItemProperty -Path $AddInRegPath -Name "Manifest" -Value $manifestUri
}

function Ensure-WordAddInEnabled {
    # Đảm bảo Word 2013/2016/2019/2021/2024/365 không tự động vô hiệu hóa (slow add-in disable) V-docx trên máy khác
    foreach ($officeVer in @("15.0", "16.0")) {
        try {
            $doNotDisablePath = "HKCU:\Software\Microsoft\Office\$officeVer\Word\Resiliency\DoNotDisableAddinList"
            if (-not (Test-Path $doNotDisablePath)) {
                New-Item -Path $doNotDisablePath -Force | Out-Null
            }
            Set-ItemProperty -Path $doNotDisablePath -Name $AddInKeyName -Type DWord -Value 1 -ErrorAction SilentlyContinue

            # Xóa khỏi danh sách DisabledItems nếu trước đây máy từng bị Word khóa Add-in do thiếu VSTO Runtime
            $disabledPath = "HKCU:\Software\Microsoft\Office\$officeVer\Word\Resiliency\DisabledItems"
            if (Test-Path $disabledPath) {
                $props = Get-ItemProperty -Path $disabledPath -ErrorAction SilentlyContinue
                if ($props) {
                    foreach ($p in $props.PSObject.Properties) {
                        if ($p.Name -like "PS*") { continue }
                        if ($p.Value -is [byte[]]) {
                            $decoded = [System.Text.Encoding]::Unicode.GetString($p.Value)
                            if ($decoded -like "*VnDocAssist*" -or $decoded -like "*V-docx*") {
                                Remove-ItemProperty -Path $disabledPath -Name $p.Name -ErrorAction SilentlyContinue
                            }
                        }
                    }
                }
            }
        }
        catch {
            # Bỏ qua an toàn nếu phiên bản Office đó không tồn tại
        }
    }
}

function Test-VstoRuntimeInstalled {
    $keys = @(
        "HKLM:\SOFTWARE\Microsoft\VSTO Runtime Setup\v4R",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\VSTO Runtime Setup\v4R"
    )
    foreach ($k in $keys) {
        if (Test-Path $k) {
            return $true
        }
    }
    return $false
}

function Write-InstallVerificationLog {
    param([string]$Folder, [bool]$InclusionOk)
    try {
        $logPath = Join-Path $Folder "install_log.txt"
        $vstoOk = Test-VstoRuntimeInstalled
        $manifestVal = (Get-ItemProperty -Path $AddInRegPath -Name "Manifest" -ErrorAction SilentlyContinue).Manifest
        $lines = @(
            "V-docx v1.7.0 Install Verification ($(Get-Date -Format 'yyyy-MM-dd HH:mm:ss'))",
            "InstallDir: $Folder",
            "VSTO Runtime Installed: $vstoOk",
            "VSTO Inclusion List Registered: $InclusionOk",
            "Manifest URI: $manifestVal",
            "LoadBehavior: 3"
        )
        Set-Content -Path $logPath -Value $lines -Encoding UTF8
    }
    catch { }
}

function Remove-AddInRegistry {
    if (Test-Path $AddInRegPath) {
        Remove-Item -Path $AddInRegPath -Recurse -Force
        Write-Host "[OK] Da xoa dang ky Word Add-in trong Registry." -ForegroundColor Green
    }
    if (Test-Path $InclusionRegPath) {
        Remove-Item -Path $InclusionRegPath -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Resolve-PayloadDirectory {
    param([string]$BaseDir)

    $candidates = @(
        $BaseDir,
        (Join-Path $BaseDir "files"),
        (Join-Path $BaseDir "..\dist\staging"),
        (Join-Path $BaseDir "..\src\VnDocAssist.WordAddIn\bin\Release")
    )

    foreach ($dir in $candidates) {
        if (Test-Path -LiteralPath $dir) {
            $resolved = (Resolve-Path -LiteralPath $dir).Path
            $vsto = Join-Path $resolved "VnDocAssist.WordAddIn.vsto"
            if (Test-Path -LiteralPath $vsto) {
                return $resolved
            }
        }
    }

    return $null
}

switch ($Action) {
    "TrustCertificateOnly" {
        $incOk = Register-VstoInclusionTrust -Folder $InstallDir
        Trust-AddInCertificate -Folder $InstallDir
        Register-WordAddInRegistry -Folder $InstallDir
        Ensure-WordAddInEnabled
        Write-InstallVerificationLog -Folder $InstallDir -InclusionOk $incOk
        exit 0
    }

    "PostInstall" {
        $incOk = Register-VstoInclusionTrust -Folder $InstallDir
        Trust-AddInCertificate -Folder $InstallDir
        Register-WordAddInRegistry -Folder $InstallDir
        Ensure-WordAddInEnabled
        Write-InstallVerificationLog -Folder $InstallDir -InclusionOk $incOk
        exit 0
    }

    "CleanRegistryOnly" {
        Remove-AddInRegistry
        exit 0
    }

    "Uninstall" {
        Write-Host "=== GO CAI DAT V-DOCX ===" -ForegroundColor Cyan
        $wordProc = Get-Process -Name "WINWORD" -ErrorAction SilentlyContinue
        if ($wordProc) {
            Write-Warning "Microsoft Word dang mo. Vui long dong tat ca cua so Word roi chay lai."
            exit 1
        }

        Remove-AddInRegistry
        if (Test-Path -LiteralPath $InstallDir) {
            Remove-Item -LiteralPath $InstallDir -Recurse -Force
            Write-Host "[OK] Da xoa thu muc cai dat: $InstallDir" -ForegroundColor Green
        }
        Write-Host "Luu y: Cau hinh co quan & tu dien rieng tai '$env:APPDATA\VnDocAssist' van duoc giu lai." -ForegroundColor Yellow
        Write-Host "Hoan tat go cai dat!" -ForegroundColor Green
        exit 0
    }

    "Install" {
        Write-Host "=== CAI DAT ADD-IN WORD: V-DOCX (v1.7.0) ===" -ForegroundColor Cyan

        $wordProc = Get-Process -Name "WINWORD" -ErrorAction SilentlyContinue
        if ($wordProc) {
            Write-Warning "Phat hien Microsoft Word dang mo. Vui long dong tat ca cua so Word truoc khi cai dat."
            exit 1
        }

        $payloadDir = Resolve-PayloadDirectory -BaseDir $SourceDir

        # Nếu đang chạy trực tiếp trong thư mục mã nguồn (chưa biên dịch), tự động gọi Build-Installer.ps1 trước
        if (-not $payloadDir) {
            $buildScript = Join-Path $SourceDir "Build-Installer.ps1"
            if (Test-Path -LiteralPath $buildScript) {
                Write-Host "Chua thay tep da bien dich (.vsto). Dang tu dong chay Build-Installer.ps1 de bien dich..." -ForegroundColor Yellow
                & $buildScript
                $payloadDir = Resolve-PayloadDirectory -BaseDir $SourceDir
            }
        }

        if (-not $payloadDir) {
            throw "Khong tim thay file VnDocAssist.WordAddIn.vsto. Neu ban dang o thu muc ma nguon, hay cai Visual Studio 2022 (workload Office/SharePoint development) roi chay Build-Installer.bat truoc."
        }

        Write-Host "[OK] Tim thay tep Add-in tai: $payloadDir" -ForegroundColor Green

        if (-not (Test-VstoRuntimeInstalled)) {
            $vstorInstaller = Join-Path $payloadDir "vstor_redist.exe"
            if (Test-Path -LiteralPath $vstorInstaller) {
                Write-Host "Dang cai dat thanh phan nen Microsoft Office (VSTO Runtime)..." -ForegroundColor Yellow
                Start-Process -FilePath $vstorInstaller -ArgumentList "/q /norestart" -Verb RunAs -Wait
            }
            else {
                Write-Warning "May chua co Visual Studio Tools for Office Runtime (VSTO Runtime). Neu Word khong hien Add-in, hay cai vstor_redist.exe."
            }
        }

        if (-not (Test-Path -LiteralPath $InstallDir)) {
            New-Item -ItemType Directory -Path $InstallDir -Force | Out-Null
        }

        Write-Host "Dang sao chep tep Add-in vao $InstallDir ..."
        Get-ChildItem -LiteralPath $payloadDir | Where-Object { $_.Name -ne "vstor_redist.exe" } | ForEach-Object {
            Copy-Item -LiteralPath $_.FullName -Destination $InstallDir -Recurse -Force
        }

        $incOk = Register-VstoInclusionTrust -Folder $InstallDir
        Trust-AddInCertificate -Folder $InstallDir
        Register-WordAddInRegistry -Folder $InstallDir
        Ensure-WordAddInEnabled
        Write-InstallVerificationLog -Folder $InstallDir -InclusionOk $incOk

        Write-Host ""
        Write-Host "=========================================================" -ForegroundColor Green
        Write-Host " CAI DAT V-DOCX THANH CONG!" -ForegroundColor Green
        Write-Host " Hay mo Microsoft Word va chon tab 'V-docx'." -ForegroundColor Green
        Write-Host " Bam nut 'Don vi & Nguoi ky' de thiet lap lan dau." -ForegroundColor Green
        Write-Host "=========================================================" -ForegroundColor Green
    }
}
