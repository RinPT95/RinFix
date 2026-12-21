# ==============================================================================
# RinFix Office Suite v2.0.1 - Trinh Quan Ly Cai Dat & Go Sach Tron Bo Word+Excel
# Da va triet de loi nuot log & bao sai THAT BAI (PowerShell 5.1 pipeline capture):
#   - Chay truc tiep script con trong cung phien PowerShell (khong goi long powershell.exe)
#   - Khong gan output vao bien -> hien thi truc tiep 100% log mau & cau hoi Y/N!
#   - Xac minh 2 lop doc lap: [int]ExitCode == 0 + kiem tra truc tiep tep .dotm/.xlam
# ==============================================================================
param(
    [ValidateSet("Menu", "All", "Word", "Excel", "Clean")]
    [string]$Mode = "Menu"
)

[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"

$toolsDir  = Split-Path -Parent $MyInvocation.MyCommand.Path
$suiteRoot = Split-Path -Parent $toolsDir
$cleanPs1  = Join-Path $toolsDir "clean_old_versions.ps1"
$wordPs1   = Join-Path $toolsDir "install_word.ps1"
$excelPs1  = Join-Path $toolsDir "install_excel.ps1"

$script:LastStepExitCode = 1

function Invoke-SuiteStep([string]$ScriptPath, [hashtable]$NamedParams) {
    $script:LastStepExitCode = 1
    $global:LASTEXITCODE = 0
    if (!(Test-Path -LiteralPath $ScriptPath)) {
        Write-Host "[LOI] Khong tim thay kich ban: $ScriptPath" -ForegroundColor Red
        return
    }
    try {
        if ($NamedParams -and $NamedParams.Count -gt 0) {
            & $ScriptPath @NamedParams
        } else {
            & $ScriptPath
        }
        if ($null -eq $global:LASTEXITCODE) {
            $script:LastStepExitCode = 0
        } else {
            $script:LastStepExitCode = [int]$global:LASTEXITCODE
        }
    } catch {
        Write-Host "[LOI THUC THI] $($_.Exception.Message)" -ForegroundColor Red
        $script:LastStepExitCode = 1
    }
}

Write-Host "==============================================================" -ForegroundColor Cyan
Write-Host "   RINFIX OFFICE SUITE v2.0.1 - BO CAI DAT TRON BO WORD+EXCEL " -ForegroundColor Cyan
Write-Host "   Copyright (c) Tien Pham - https://rinapp.ap.net            " -ForegroundColor Cyan
Write-Host "==============================================================" -ForegroundColor Cyan
Write-Host ""

if ($Mode -eq "Menu") {
    Write-Host "Chon thao tac ban muon thuc hien:" -ForegroundColor White
    Write-Host "  [1] Go bo sach ban cu + Cai dat TRON BO Word & Excel (Khuyen dung)" -ForegroundColor Green
    Write-Host "  [2] Go bo sach ban cu + Chi cai dat RinWord Fix v2.0.0 (Word)" -ForegroundColor White
    Write-Host "  [3] Go bo sach ban cu + Chi cai dat RinExcel Fix v2.0.0 (Excel)" -ForegroundColor White
    Write-Host "  [4] Chi GO BO SACH toan bo cac ban cai dat cu (Word & Excel)" -ForegroundColor Yellow
    Write-Host "  [0] Thoat" -ForegroundColor Gray
    Write-Host ""
    $choice = Read-Host "Nhap lua chon (0-4) [Mac dinh: 1]"
    if ([string]::IsNullOrWhiteSpace($choice)) { $choice = "1" }
    switch ($choice.Trim()) {
        "1" { $Mode = "All" }
        "2" { $Mode = "Word" }
        "3" { $Mode = "Excel" }
        "4" { $Mode = "Clean" }
        "0" { Write-Host "Da thoat." -ForegroundColor Gray; exit 0 }
        default { Write-Host "[LOI] Lua chon khong hop le!" -ForegroundColor Red; exit 1 }
    }
}

Write-Host ""
if ($Mode -eq "Clean") {
    Invoke-SuiteStep $cleanPs1 @{ Target = "All"; AskBackupOtherAddIns = $true }
    Write-Host "==============================================================" -ForegroundColor Green
    Write-Host "  DA GO BO SACH TOAN BO CAC BAN ADD-IN CU TREN WORD & EXCEL!  " -ForegroundColor Green
    Write-Host "==============================================================" -ForegroundColor Green
    exit 0
}

# Luon go bo sach ban cu truoc khi cai moi (tranh xung dot Registry & STARTUP!)
$cleanTarget = if ($Mode -eq "All") { "All" } else { $Mode }
Invoke-SuiteStep $cleanPs1 @{ Target = $cleanTarget; AskBackupOtherAddIns = $true }

$wordOk  = $true
$excelOk = $true

if ($Mode -eq "All" -or $Mode -eq "Word") {
    Invoke-SuiteStep $wordPs1 @{}
    $ecW = [int]$script:LastStepExitCode
    $wDefPath = Join-Path $env:APPDATA "Microsoft\Word\STARTUP\RinWordFix.dotm"
    $wLocPath = Join-Path $suiteRoot "dist_local\RinWordFix.dotm"
    $wHasFile = ((Test-Path -LiteralPath $wDefPath) -and ((Get-Item -LiteralPath $wDefPath).Length -gt 2000)) -or
                ((Test-Path -LiteralPath $wLocPath) -and ((Get-Item -LiteralPath $wLocPath).Length -gt 2000))
    $wordOk = ($ecW -eq 0) -and $wHasFile
    Write-Host ""
}

if ($Mode -eq "All" -or $Mode -eq "Excel") {
    Invoke-SuiteStep $excelPs1 @{}
    $ecE = [int]$script:LastStepExitCode
    $eDefPath = Join-Path $env:APPDATA "Microsoft\AddIns\RinExcelFix.xlam"
    $eHasFile = (Test-Path -LiteralPath $eDefPath) -and ((Get-Item -LiteralPath $eDefPath).Length -gt 2000)
    $excelOk = ($ecE -eq 0) -and $eHasFile
    Write-Host ""
}

Write-Host "==============================================================" -ForegroundColor Cyan
Write-Host "  BANG TONG KET CAI DAT RINFIX OFFICE SUITE v2.0.1            " -ForegroundColor Cyan
Write-Host "==============================================================" -ForegroundColor Cyan
if ($Mode -eq "All" -or $Mode -eq "Word") {
    if ($wordOk)  { Write-Host "  * Microsoft Word  (RinWord Fix v2.0.0)  : THANH CONG 100%" -ForegroundColor Green }
    else          { Write-Host "  * Microsoft Word  (RinWord Fix v2.0.0)  : THAT BAI (xem log chi tiet o tren)" -ForegroundColor Red }
}
if ($Mode -eq "All" -or $Mode -eq "Excel") {
    if ($excelOk) { Write-Host "  * Microsoft Excel (RinExcel Fix v2.0.0) : THANH CONG 100%" -ForegroundColor Green }
    else          { Write-Host "  * Microsoft Excel (RinExcel Fix v2.0.0) : THAT BAI (xem log chi tiet o tren)" -ForegroundColor Red }
}
Write-Host "  * Ban sao di dong (.dotm / .xlam)       : $suiteRoot\dist_local\" -ForegroundColor White
Write-Host "==============================================================" -ForegroundColor Cyan

if ($wordOk -and $excelOk) {
    Write-Host ""
    Write-Host "Mo Microsoft Word / Excel -> Ban se thay Tab [RinWord Fix] va [RinExcel Fix]!" -ForegroundColor Cyan
    exit 0
} else {
    exit 1
}
