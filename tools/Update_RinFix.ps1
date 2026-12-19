# ==============================================================================
# RinFix Suite v2.0.0 - Trinh Tu Dong Lien Ket & Cap Nhat Truc Tiep Tu GitHub
# [LOCKED & VERIFIED] - Tang 4: GitHub Direct Auto-Updater (0% tep trong %TEMP%)
# Ho tro:
#   -SilentNotify : Kiem tra ngam khi mo Office, chi hien hop thoai neu co ban moi
#   -ForceUpdate  : Tai truc tiep goi Release moi tu GitHub & nang cap de khong trung lap
# Copyright (C) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai
# ==============================================================================
param(
    [switch]$SilentNotify,
    [switch]$ForceUpdate
)

[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$ErrorActionPreference = "Stop"

$repoSlug     = "RinPT95/RinFix"
$apiLatestUrl = "https://api.github.com/repos/$repoSlug/releases/latest"
$localAppRoot = if ($env:LOCALAPPDATA) { Join-Path $env:LOCALAPPDATA "RinFix" } else { Join-Path $env:APPDATA "RinFix" }
$verFile      = Join-Path $localAppRoot "VERSION"
$curVer       = if (Test-Path -LiteralPath $verFile) { (Get-Content -LiteralPath $verFile -Raw).Trim() } else { "2.0.0" }

$regCfgPath   = "HKCU:\Software\VB and VBA Program Settings\RinFix\Config"
$customUrl    = ""
if (Test-Path $regCfgPath) {
    $customUrl = (Get-ItemProperty -Path $regCfgPath -Name "CustomUpdateUrl" -ErrorAction SilentlyContinue).CustomUpdateUrl
}

function Compare-SemVerString([string]$v1, [string]$v2) {
    $a = ($v1.TrimStart("v", "V")).Split(".")
    $b = ($v2.TrimStart("v", "V")).Split(".")
    $max = [Math]::Max($a.Length, $b.Length)
    for ($i = 0; $i -lt $max; $i++) {
        $n1 = if ($i -lt $a.Length -and ($a[$i] -match '^\d+$')) { [int]$a[$i] } else { 0 }
        $n2 = if ($i -lt $b.Length -and ($b[$i] -match '^\d+$')) { [int]$b[$i] } else { 0 }
        if ($n1 -gt $n2) { return 1 }
        if ($n1 -lt $n2) { return -1 }
    }
    return 0
}

$remoteVer = ""
$zipUrl    = ""
$relTitle  = ""

try {
    if ($customUrl -and $customUrl.Length -gt 5) {
        $manifest = Invoke-RestMethod -Uri $customUrl -TimeoutSec 5 -Headers @{ "User-Agent" = "RinFix-Updater/$curVer" }
        $remoteVer = ($manifest.version).ToString().TrimStart("v", "V")
        $zipUrl    = ($manifest.download_url).ToString()
        $relTitle  = ($manifest.notes).ToString()
    } else {
        $rel = Invoke-RestMethod -Uri $apiLatestUrl -TimeoutSec 6 -Headers @{ "User-Agent" = "RinFix-Updater/$curVer" }
        $remoteVer = ($rel.tag_name).ToString().TrimStart("v", "V")
        $relTitle  = ($rel.name).ToString()
        foreach ($asset in $rel.assets) {
            if ($asset.name -like "*.zip") {
                $zipUrl = $asset.browser_download_url
                break
            }
        }
        if (!$zipUrl) {
            $zipUrl = "https://github.com/$repoSlug/releases/latest/download/RinFix_Suite_Setup.zip"
        }
    }
} catch {
    if ($SilentNotify) { exit 0 }
    Write-Host "[LOI] Khong the ket noi den may chu cap nhat GitHub ($repoSlug): $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

if (!$remoteVer -or ((Compare-SemVerString $remoteVer $curVer) -le 0)) {
    if (!$SilentNotify) {
        Write-Host "Ban dang dung phien ban RinFix Suite moi nhat (v$curVer)!" -ForegroundColor Green
    }
    exit 0
}

if ($SilentNotify -and !$ForceUpdate) {
    Add-Type -AssemblyName System.Windows.Forms
    $msg = "Da co phien ban moi RinFix Suite v$remoteVer tren GitHub (hien tai: v$curVer)!`r`n" +
           "$relTitle`r`n`r`n" +
           "Ban co muon tai va cap nhat truc tiep ngay bay gio khong?`r`n" +
           "(Luu y: Hay luu tai lieu Word/Excel dang lam viec truoc khi bam Yes)"
    $ans = [System.Windows.Forms.MessageBox]::Show($msg, "RinFix Auto-Update v$remoteVer", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Information)
    if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) { exit 0 }
}

$updatesDir = Join-Path $localAppRoot "updates"
$extractDir = Join-Path $updatesDir "extracted_latest"
$zipDest    = Join-Path $updatesDir "RinFix_Suite_Update.zip"

if (Test-Path -LiteralPath $updatesDir) { Remove-Item -LiteralPath $updatesDir -Recurse -Force -ErrorAction SilentlyContinue }
New-Item -Path $updatesDir -ItemType Directory -Force | Out-Null

Write-Host "Dang tai goi cap nhat RinFix Suite v$remoteVer tu: $zipUrl ..." -ForegroundColor Cyan
Invoke-WebRequest -Uri $zipUrl -OutFile $zipDest -UseBasicParsing -TimeoutSec 30

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::ExtractToDirectory($zipDest, $extractDir)

$newInstaller = Get-ChildItem -Path $extractDir -Filter "Install_RinFix.ps1" -Recurse | Select-Object -First 1
if (!$newInstaller) {
    Write-Host "[LOI] Goi cap nhat khong hop le (thieu Install_RinFix.ps1)!" -ForegroundColor Red
    exit 1
}

Write-Host "Dang tien hanh nang cap truc tiep len v$remoteVer..." -ForegroundColor Green
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $newInstaller.FullName -SilentUpdate
$code = $LASTEXITCODE

Remove-Item -LiteralPath $updatesDir -Recurse -Force -ErrorAction SilentlyContinue
if ($code -eq 0) {
    Write-Host "Cap nhat RinFix Suite len phien ban v$remoteVer THANH CONG!" -ForegroundColor Green
}
exit $code
