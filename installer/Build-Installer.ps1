<#
.SYNOPSIS
    Script tự động build Release Word VSTO Add-in và đóng gói thành bộ cài đặt đơn giản 1 chạm.
.DESCRIPTION
    Chạy trên máy Windows có Visual Studio 2022 (workload Office/SharePoint development).
    Đầu ra tại thư mục dist\:
      1) dist\VnDocAssist_Setup.exe           (nếu máy có cài Inno Setup 6)
      2) dist\VnDocAssist_BoCai_TrucTiep.zip  (luôn được tạo - giải nén & bấm CaiDat_VnDocAssist.bat)
#>
$ErrorActionPreference = "Stop"

$InstallerDir = $PSScriptRoot
$RepoRoot = (Resolve-Path (Join-Path $InstallerDir "..")).Path
$AddInProj = Join-Path $RepoRoot "src\VnDocAssist.WordAddIn\VnDocAssist.WordAddIn.csproj"
$CertDir = Join-Path $InstallerDir "cert"
$PfxPath = Join-Path $CertDir "VnDocAssist_CodeSign.pfx"
$CerPath = Join-Path $CertDir "VnDocAssist_Public.cer"
$DistDir = Join-Path $RepoRoot "dist"
$StagingDir = Join-Path $DistDir "staging"
$PortableDir = Join-Path $DistDir "V-docx_BoCai_TrucTiep"

Write-Host "==============================================================" -ForegroundColor Cyan
Write-Host "  DONG GOI BO CAI DAT WORD ADD-IN: V-DOCX (v1.6.0)" -ForegroundColor Cyan
Write-Host "  Ban quyen (c) 2026 Nguyen Hoang Vuong - UBKT Dang uy xa Ham Thanh" -ForegroundColor Cyan
Write-Host "==============================================================" -ForegroundColor Cyan

# Kiem tra nhanh ma nguon co dung ban moi nhat chua
$DesignerFile = Join-Path $RepoRoot "src\VnDocAssist.WordAddIn\ThisAddIn.Designer.cs"
if (-not (Test-Path $DesignerFile) -or -not (Select-String -Path $DesignerFile -Pattern "StartupObjectAttribute" -Quiet)) {
    throw "Ma nguon trong thu muc nay la BAN CU (thieu StartupObjectAttribute trong ThisAddIn.Designer.cs). Hay XOA thu muc cu va giai nen lai file addin.zip moi nhat."
}

# 1. Tìm MSBuild của Visual Studio
$vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
$msbuild = $null
if (Test-Path $vswhere) {
    $msbuild = & $vswhere -latest -requires Microsoft.Component.MSBuild -find "MSBuild\**\Bin\MSBuild.exe" | Select-Object -First 1
}
if (-not $msbuild -or -not (Test-Path $msbuild)) {
    throw "Khong tim thay MSBuild.exe. Hay cai Visual Studio 2022 voi workload 'Office/SharePoint development'."
}
Write-Host "[1/5] Tim thay MSBuild: $msbuild" -ForegroundColor Green

# 2. Tạo chứng chỉ ký số nội bộ (.pfx & .cer) nếu chưa có để VSTO tự ký manifest
if (-not (Test-Path $CertDir)) {
    New-Item -ItemType Directory -Path $CertDir -Force | Out-Null
}
$Thumbprint = $null
if (-not (Test-Path $PfxPath)) {
    Write-Host "[2/5] Dang tao chung chi ky so noi bo cho V-docx..." -ForegroundColor Yellow
    $cert = New-SelfSignedCertificate `
        -Type CodeSigningCert `
        -Subject "CN=V-docx - Nguyen Hoang Vuong" `
        -CertStoreLocation "Cert:\CurrentUser\My" `
        -KeyExportPolicy Exportable `
        -NotAfter (Get-Date).AddYears(10)

    $Thumbprint = $cert.Thumbprint
    # Xuat PFX khong mat khau (tuong thich PowerShell 5.1 & MSBuild tu dong) va CER cong khai
    [System.IO.File]::WriteAllBytes($PfxPath, $cert.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Pfx))
    [System.IO.File]::WriteAllBytes($CerPath, $cert.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Cert))
    Write-Host "      Da tao chung chi: $PfxPath" -ForegroundColor Green
}
else {
    Write-Host "[2/5] Su dung chung chi ky so co san: $PfxPath" -ForegroundColor Green
    $keyFlags = [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::PersistKeySet -bor [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable
    $x509 = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2 -ArgumentList @($PfxPath, "", $keyFlags)
    $Thumbprint = $x509.Thumbprint
    if (-not (Test-Path $CerPath)) {
        [System.IO.File]::WriteAllBytes($CerPath, $x509.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Cert))
    }

    # Dam bao chung chi nam trong Cert:\CurrentUser\My de MSBuild SignFile tim thay theo Thumbprint
    $myStore = New-Object System.Security.Cryptography.X509Certificates.X509Store("My", "CurrentUser")
    $myStore.Open("ReadWrite")
    if (-not ($myStore.Certificates | Where-Object { $_.Thumbprint -eq $Thumbprint })) {
        $myStore.Add($x509)
    }
    $myStore.Close()
}

# 3. Build Release dự án VSTO (restore cả Core trước để tạo project.assets.json)
Write-Host "[3/5] Dang bien dich Release V-docx..." -ForegroundColor Yellow
$CoreProj = Join-Path $RepoRoot "src\VnDocAssist.Core\VnDocAssist.Core.csproj"
& $msbuild $CoreProj /t:Restore /v:minimal
& $msbuild $AddInProj /t:Rebuild /p:Configuration=Release /p:SignManifests=true /p:ManifestKeyFile="$PfxPath" /p:ManifestCertificateThumbprint="$Thumbprint" /p:CertificateThumbprint="$Thumbprint" /v:minimal
if ($LASTEXITCODE -ne 0) {
    Write-Host ""
    Write-Host "--- THONG TIN CHAN DOAN LOI BIEN DICH ---" -ForegroundColor Yellow
    try {
        $msbuildRoot = Split-Path (Split-Path (Split-Path $msbuild -Parent) -Parent) -Parent
        $officeTargets = Get-ChildItem -Path $msbuildRoot -Filter "Microsoft.VisualStudio.Tools.Office.targets" -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($officeTargets) {
            Write-Host "Office.targets: $($officeTargets.FullName)" -ForegroundColor Gray
            $lines = Get-Content -Path $officeTargets.FullName
            for ($i = 194; $i -lt [Math]::Min(220, $lines.Count); $i++) {
                Write-Host ("{0,4}: {1}" -f ($i + 1), $lines[$i]) -ForegroundColor Gray
            }
        }
        $builtDll = Join-Path $RepoRoot "src\VnDocAssist.WordAddIn\bin\Release\VnDocAssist.WordAddIn.dll"
        if (Test-Path $builtDll) {
            $asm = [System.Reflection.Assembly]::ReflectionOnlyLoadFrom($builtDll)
            Write-Host "Referenced assemblies:" -ForegroundColor Gray
            $asm.GetReferencedAssemblies() | ForEach-Object { Write-Host "  - $($_.FullName)" -ForegroundColor Gray }
            $t = $asm.GetType("VnDocAssist.WordAddIn.ThisAddIn", $false)
            if ($t) {
                Write-Host "ThisAddIn custom attributes:" -ForegroundColor Gray
                [System.Reflection.CustomAttributeData]::GetCustomAttributes($t) | ForEach-Object { Write-Host "  - $_" -ForegroundColor Gray }
            }
        }
    }
    catch {
        Write-Host "Diagnostic note: $($_.Exception.Message)" -ForegroundColor Gray
    }
    throw "Bien dich that bai! Kiem tra da cai workload 'Office/SharePoint development' va '.NET Framework 4.8 targeting pack'."
}

$ReleaseBin = Join-Path $RepoRoot "src\VnDocAssist.WordAddIn\bin\Release"
if (-not (Test-Path (Join-Path $ReleaseBin "VnDocAssist.WordAddIn.vsto"))) {
    throw "Khong tim thay VnDocAssist.WordAddIn.vsto trong $ReleaseBin"
}

# 4. Chuẩn bị thành phần nền VSTO Runtime (để máy khác cài chạy ngay không cần cài thêm môi trường)
Write-Host "[4/5] Dang chuan bi tep thanh pham & thanh phan nen cho may khac..." -ForegroundColor Yellow
foreach ($dir in @($StagingDir, $PortableDir)) {
    if (Test-Path $dir) { Remove-Item $dir -Recurse -Force }
    New-Item -ItemType Directory -Path $dir -Force | Out-Null
}

$allowedExtensions = @(".dll", ".vsto", ".manifest", ".config", ".xml")
Get-ChildItem -Path $ReleaseBin -File | Where-Object {
    $allowedExtensions -contains $_.Extension.ToLowerInvariant()
} | Copy-Item -Destination $StagingDir -Force

if (Test-Path $CerPath) {
    Copy-Item -Path $CerPath -Destination $StagingDir -Force
}

# Xác minh đủ toàn bộ tệp lõi để chạy độc lập trên máy khác
$requiredFiles = @(
    "VnDocAssist.WordAddIn.dll",
    "VnDocAssist.Core.dll",
    "VnDocAssist.WordAddIn.vsto",
    "VnDocAssist.WordAddIn.dll.manifest",
    "Microsoft.Office.Tools.Common.v4.0.Utilities.dll",
    "VnDocAssist_Public.cer"
)
foreach ($rf in $requiredFiles) {
    if (-not (Test-Path (Join-Path $StagingDir $rf))) {
        throw "Thieu tep bat buoc '$rf' trong thu muc staging! Khong the dong goi bo cai doc lap."
    }
}
Write-Host "      [OK] Da xac minh du $($requiredFiles.Count) tep loi cua Add-in." -ForegroundColor Green

$PrereqDir = Join-Path $InstallerDir "prereqs"
if (-not (Test-Path $PrereqDir)) {
    New-Item -ItemType Directory -Path $PrereqDir -Force | Out-Null
}

$vstorPrereq = Join-Path $PrereqDir "vstor_redist.exe"
$hasValidVstor = (Test-Path $vstorPrereq) -and ((Get-Item $vstorPrereq).Length -gt 10MB)

if (-not $hasValidVstor) {
    # 4a. Tìm sẵn trong thư mục Visual Studio / ClickOnce Bootstrapper trên máy
    $localVstorCandidates = @(
        "${env:ProgramFiles(x86)}\Microsoft SDKs\ClickOnce Bootstrapper\Packages\VSTOR40\vstor_redist.exe",
        "${env:ProgramFiles}\Microsoft SDKs\ClickOnce Bootstrapper\Packages\VSTOR40\vstor_redist.exe",
        "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Shared\Packages\VSTOR40\vstor_redist.exe"
    )
    $foundLocalVstor = $localVstorCandidates | Where-Object { (Test-Path $_) -and ((Get-Item $_).Length -gt 10MB) } | Select-Object -First 1
    if ($foundLocalVstor) {
        Write-Host "      [OK] Tim thay VSTO Runtime co san tren may: $foundLocalVstor" -ForegroundColor Green
        Copy-Item -Path $foundLocalVstor -Destination $vstorPrereq -Force
        $hasValidVstor = $true
    }
}

if (-not $hasValidVstor) {
    # 4b. Tự động tải bản chính thức từ Microsoft (chỉ tải 1 lần, lưu cache trong installer\prereqs\)
    Write-Host "      Dang tai Microsoft VSTO Runtime (khoang 40 MB) de dong goi san vao file cai dat..." -ForegroundColor Yellow
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $vstorUrls = @(
        "https://go.microsoft.com/fwlink/?LinkId=140384",
        "https://download.microsoft.com/download/8/6/4/8641e164-7796-4b34-81c7-30d24a5bd533/vstor_redist.exe",
        "https://download.microsoft.com/download/7/A/F/7AFA5695-2B52-44AA-9A2D-FC431C231EDC/vstor_redist.exe"
    )
    foreach ($url in $vstorUrls) {
        try {
            $tmpDownload = "$vstorPrereq.download"
            if (Test-Path $tmpDownload) { Remove-Item $tmpDownload -Force }
            Invoke-WebRequest -Uri $url -OutFile $tmpDownload -UseBasicParsing -MaximumRedirection 10 -TimeoutSec 120
            if ((Test-Path $tmpDownload) -and ((Get-Item $tmpDownload).Length -gt 10MB)) {
                Move-Item -Path $tmpDownload -Destination $vstorPrereq -Force
                $hasValidVstor = $true
                Write-Host "      [OK] Da tai thanh cong Microsoft VSTO Runtime (vstor_redist.exe)." -ForegroundColor Green
                break
            }
            if (Test-Path $tmpDownload) { Remove-Item $tmpDownload -Force }
        }
        catch {
            Write-Host "      [Thu link du phong] Khong tai duoc tu $url" -ForegroundColor DarkYellow
        }
    }
}

if ($hasValidVstor) {
    Copy-Item -Path $vstorPrereq -Destination $StagingDir -Force
    Write-Host "      [OK] Da tich hop san VSTO Runtime -> bo cai chay doc lap tren moi may tinh khac!" -ForegroundColor Green
}
else {
    Write-Warning "Khong tai duoc vstor_redist.exe (co the may dang mat mang). File Setup van tao duoc nhung may khac chua co VSTO Runtime se can cai vstor_redist.exe. Hay tai thu cong tu microsoft.com/download/details.aspx?id=105522 va dat vao installer\prereqs\vstor_redist.exe roi chay lai."
}

# Tạo bản Portable 1 chạm (chứa sẵn CaiDat_VnDocAssist.bat + GoCaiDat_VnDocAssist.bat + VSTO Runtime nếu có)
$PortableFilesDir = Join-Path $PortableDir "files"
New-Item -ItemType Directory -Path $PortableFilesDir -Force | Out-Null
Copy-Item -Path (Join-Path $StagingDir "*") -Destination $PortableFilesDir -Recurse -Force
Copy-Item -Path (Join-Path $InstallerDir "Install-AddIn.ps1") -Destination $PortableDir -Force
Copy-Item -Path (Join-Path $InstallerDir "CaiDat_VnDocAssist.bat") -Destination $PortableDir -Force
Copy-Item -Path (Join-Path $InstallerDir "GoCaiDat_VnDocAssist.bat") -Destination $PortableDir -Force

$ZipPath = Join-Path $DistDir "V-docx_BoCai_TrucTiep.zip"
if (Test-Path $ZipPath) { Remove-Item $ZipPath -Force }
Compress-Archive -Path (Join-Path $PortableDir "*") -DestinationPath $ZipPath -Force
Write-Host "      [OK] Da tao goi cai truc tiep: $ZipPath" -ForegroundColor Green

# 5. Nếu có Inno Setup 6/7 -> đóng gói thành 1 file Setup.exe duy nhất
$isccCandidates = @(
    "${env:ProgramFiles(x86)}\Inno Setup 7\ISCC.exe",
    "${env:ProgramFiles}\Inno Setup 7\ISCC.exe",
    "$env:LOCALAPPDATA\Programs\Inno Setup 7\ISCC.exe",
    "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
    "${env:ProgramFiles}\Inno Setup 6\ISCC.exe",
    "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe"
)
$iscc = $isccCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1

if (-not $iscc) {
    $cmdIscc = Get-Command "ISCC.exe" -ErrorAction SilentlyContinue
    if ($cmdIscc) {
        $iscc = $cmdIscc.Source
    }
}
if (-not $iscc) {
    $regRoots = @(
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*",
        "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*"
    )
    foreach ($root in $regRoots) {
        $innoReg = Get-ItemProperty -Path $root -ErrorAction SilentlyContinue |
            Where-Object { $_.DisplayName -like "Inno Setup*" -and $_.InstallLocation } |
            Select-Object -First 1
        if ($innoReg) {
            $candidate = Join-Path $innoReg.InstallLocation "ISCC.exe"
            if (Test-Path $candidate) {
                $iscc = $candidate
                break
            }
        }
    }
}

if ($iscc) {
    Write-Host "[5/5] Dang bien dich 1 file duy nhat V-docx_Setup.exe bang: $iscc" -ForegroundColor Yellow
    & $iscc (Join-Path $InstallerDir "VnDocAssist.iss")
    $exeOut = Join-Path $DistDir "V-docx_Setup.exe"
    if ($LASTEXITCODE -eq 0 -and (Test-Path $exeOut)) {
        Write-Host "      [OK] Da tao bo cai 1 file: $exeOut" -ForegroundColor Green
    }
    else {
        Write-Host "      [LOI] Inno Setup khong tao duoc file V-docx_Setup.exe (ma loi: $LASTEXITCODE)." -ForegroundColor Red
        Write-Host "      Hay mo file VnDocAssist.iss trong Inno Setup Compiler va bam Ctrl+F9 de xem chi tiet." -ForegroundColor Yellow
    }
}
else {
    Write-Host "[5/5] Chua tim thay Inno Setup 6/7 (ISCC.exe) -> bo qua tao .exe (van co V-docx_BoCai_TrucTiep.zip)." -ForegroundColor Yellow
    Write-Host "      De tao 1 file V-docx_Setup.exe duy nhat, cai Inno Setup 6/7 (jrsoftware.org) roi chay lai script nay." -ForegroundColor Yellow
}

Write-Host ""
Write-Host "HOAN TAT DONG GOI V-DOCX! Xem thanh pham tai thu muc: $DistDir" -ForegroundColor Cyan
