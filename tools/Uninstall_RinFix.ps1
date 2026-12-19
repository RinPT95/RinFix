# ==============================================================================
# RinFix Suite v2.0.0 - Trinh Go Cai Dat Sach Se (Word & Excel)
# [LOCKED & VERIFIED] - Tang 4: Uninstaller (0% tep tam trong %TEMP%)
# Copyright (C) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai
# ==============================================================================
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Continue"

Write-Host "==============================================================" -ForegroundColor Yellow
Write-Host "  GO CAI DAT RINFIX SUITE (WORD & EXCEL ADD-IN)               " -ForegroundColor Yellow
Write-Host "==============================================================" -ForegroundColor Yellow

if ((Get-Process -Name "EXCEL" -ErrorAction SilentlyContinue) -or (Get-Process -Name "WINWORD" -ErrorAction SilentlyContinue)) {
    Write-Host "[LUU Y] Vui long luu tai lieu va dong tat ca cua so Word, Excel truoc khi go cai dat!" -ForegroundColor Red
    exit 1
}

$publicRoot = if ($env:PUBLIC) { $env:PUBLIC } else { "C:\Users\Public" }
$stageDir   = Join-Path $publicRoot "RinFix_Stage"
New-Item -Path $stageDir -ItemType Directory -Force | Out-Null
$unregVbs   = Join-Path $stageDir "unregister_excel.vbs"

$vbs = @'
On Error Resume Next
Dim xl, wb, a
Set xl = CreateObject("Excel.Application")
If Not xl Is Nothing Then
    xl.Visible = False
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Add()
    For Each a In xl.AddIns
        If LCase(a.Name) = "rinexcelfix.xlam" Then a.Installed = False
    Next
    If Not wb Is Nothing Then wb.Close False
    xl.Quit
End If
'@
[System.IO.File]::WriteAllText($unregVbs, $vbs, [System.Text.Encoding]::ASCII)
$p = Start-Process -FilePath "cscript.exe" -ArgumentList @("//Nologo", "`"$unregVbs`"") -NoNewWindow -PassThru
$null = $p.Handle
[void]$p.WaitForExit(15000)
Remove-Item -LiteralPath $stageDir -Recurse -Force -ErrorAction SilentlyContinue

$destXlam = Join-Path $env:APPDATA "Microsoft\AddIns\RinExcelFix.xlam"
$destDotm = Join-Path $env:APPDATA "Microsoft\Word\STARTUP\RinWordFix.dotm"
if (Test-Path -LiteralPath $destXlam) { Remove-Item -LiteralPath $destXlam -Force -ErrorAction SilentlyContinue }
if (Test-Path -LiteralPath $destDotm) { Remove-Item -LiteralPath $destDotm -Force -ErrorAction SilentlyContinue }

$localAppRoot = if ($env:LOCALAPPDATA) { Join-Path $env:LOCALAPPDATA "RinFix" } else { Join-Path $env:APPDATA "RinFix" }
if (Test-Path -LiteralPath $localAppRoot) { Remove-Item -LiteralPath $localAppRoot -Recurse -Force -ErrorAction SilentlyContinue }

Write-Host "Da go bo hoan toan RinFix Suite khoi Microsoft Word & Excel!" -ForegroundColor Green
