# ==============================================================================
# RinFix Suite v2.0.0 - Trinh Bien Dich & Cai Dat Hop Nhat (Word .dotm + Excel .xlam)
# [LOCKED & VERIFIED] - Tang 4: Installer & Compiler (Tuan thu 100% CLAUDE.md)
# - 0% tep tam trong %TEMP% tren o C (chi dung thu muc ASCII co dinh C:\Users\Public\RinFix_Stage)
# - Bien dich qua cscript.exe (VBScript COM thuan -> 0 loi [ref]/PIA PowerShell 5.1)
# - Tu dong sinh 2 UserForm (frmRinSpell & frmRinPageNum) khong phu thuoc .frx binary
# - Cai dat co che Auto-Update truc tiep tu GitHub tai %LOCALAPPDATA%\RinFix\tools\
# Copyright (C) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai
# ==============================================================================
param(
    [switch]$SilentUpdate
)

[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"

$toolsDir   = Split-Path -Parent $MyInvocation.MyCommand.Path
$rootDir    = Split-Path -Parent $toolsDir
$verFile    = Join-Path $rootDir "VERSION"
$appVer     = if (Test-Path -LiteralPath $verFile) { (Get-Content -LiteralPath $verFile -Raw).Trim() } else { "2.0.0" }

$sharedCore = Join-Path $rootDir "src\shared\modRinCore.bas"
$sharedSpel = Join-Path $rootDir "src\shared\modRinSpellVN.bas"

$xlXml      = Join-Path $rootDir "src\excel\customUI14.xml"
$xlCls      = Join-Path $rootDir "src\excel\clsExcelAppEvents.cls"
$xlBas      = Join-Path $rootDir "src\excel\modRinExcelFix.bas"
$xlFrmBas   = Join-Path $rootDir "src\excel\modRinExcelForms.bas"

$wdXml      = Join-Path $rootDir "src\word\customUI14.xml"
$wdCls      = Join-Path $rootDir "src\word\clsWordAppEvents.cls"
$wdBas      = Join-Path $rootDir "src\word\modRinWordFix.bas"
$wdFrmBas   = Join-Path $rootDir "src\word\modRinWordForms.bas"

$publicRoot = if ($env:PUBLIC) { $env:PUBLIC } else { "C:\Users\Public" }
$stageDir   = Join-Path $publicRoot "RinFix_Stage"

$localAppRoot = if ($env:LOCALAPPDATA) { Join-Path $env:LOCALAPPDATA "RinFix" } else { Join-Path $env:APPDATA "RinFix" }
$localTools   = Join-Path $localAppRoot "tools"
$distDir      = Join-Path $rootDir "dist"

Write-Host "==============================================================" -ForegroundColor Cyan
Write-Host "  CAI DAT RINFIX SUITE v$appVer (WORD & EXCEL ADD-IN)         " -ForegroundColor Cyan
Write-Host "  (C) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai" -ForegroundColor Cyan
Write-Host "==============================================================" -ForegroundColor Cyan
Write-Host ""

$requiredFiles = @($sharedCore, $sharedSpel, $xlXml, $xlCls, $xlBas, $xlFrmBas, $wdXml, $wdCls, $wdBas, $wdFrmBas)
foreach ($rf in $requiredFiles) {
    if (!(Test-Path -LiteralPath $rf)) {
        Write-Host "[LOI] Thieu tep ma nguon: $rf" -ForegroundColor Red
        Write-Host "Vui long giai nen TOAN BO tep ZIP truoc khi chay cai dat!" -ForegroundColor Yellow
        exit 1
    }
}

function Stop-OfficeAppGracefully([string]$ProcName, [string]$DisplayName) {
    $procs = Get-Process -Name $ProcName -ErrorAction SilentlyContinue
    if (!$procs) { return }
    if (!$SilentUpdate) {
        Write-Host "[LUU Y] Phat hien $DisplayName dang mo." -ForegroundColor Yellow
        $ans = Read-Host "Ban co muon luu va tu dong dong $DisplayName de tiep tuc cai dat? (Y/N)"
        if ($ans -notmatch "^[Yy]") {
            Write-Host "Da huy cai dat. Hay luu file va dong $DisplayName roi chay lai." -ForegroundColor Yellow
            exit 0
        }
    }
    foreach ($p in $procs) {
        try { if ($p.MainWindowHandle -ne 0) { [void]$p.CloseMainWindow() } } catch {}
    }
    for ($i = 0; $i -lt 12; $i++) {
        Start-Sleep -Milliseconds 500
        if (!(Get-Process -Name $ProcName -ErrorAction SilentlyContinue)) { return }
    }
    Stop-Process -Name $ProcName -Force -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 2
}

Stop-OfficeAppGracefully -ProcName "EXCEL" -DisplayName "Microsoft Excel"
Stop-OfficeAppGracefully -ProcName "WINWORD" -DisplayName "Microsoft Word"

Write-Host "[1/5] Chuan bi thu muc bien dich ASCII & cau hinh font Times New Roman..." -ForegroundColor White
if (Test-Path -LiteralPath $stageDir) { Remove-Item -LiteralPath $stageDir -Recurse -Force -ErrorAction SilentlyContinue }
New-Item -Path $stageDir -ItemType Directory -Force | Out-Null
New-Item -Path $distDir -ItemType Directory -Force | Out-Null

Copy-Item -LiteralPath $sharedCore -Destination (Join-Path $stageDir "modRinCore.bas") -Force
Copy-Item -LiteralPath $sharedSpel -Destination (Join-Path $stageDir "modRinSpellVN.bas") -Force
Copy-Item -LiteralPath $xlCls      -Destination (Join-Path $stageDir "clsExcelAppEvents.cls") -Force
Copy-Item -LiteralPath $xlBas      -Destination (Join-Path $stageDir "modRinExcelFix.bas") -Force
Copy-Item -LiteralPath $xlFrmBas   -Destination (Join-Path $stageDir "modRinExcelForms.bas") -Force
Copy-Item -LiteralPath $wdCls      -Destination (Join-Path $stageDir "clsWordAppEvents.cls") -Force
Copy-Item -LiteralPath $wdBas      -Destination (Join-Path $stageDir "modRinWordFix.bas") -Force
Copy-Item -LiteralPath $wdFrmBas   -Destination (Join-Path $stageDir "modRinWordForms.bas") -Force

$officeVersions = @("16.0", "15.0", "14.0")
$savedVBOM = @{}
foreach ($ver in $officeVersions) {
    foreach ($appKey in @("Excel", "Word")) {
        $appRoot = "HKCU:\Software\Microsoft\Office\$ver\$appKey"
        if (Test-Path $appRoot) {
            $secPath = "$appRoot\Security"
            if (!(Test-Path $secPath)) { New-Item -Path $secPath -Force | Out-Null }
            $curVal = (Get-ItemProperty -Path $secPath -Name "AccessVBOM" -ErrorAction SilentlyContinue).AccessVBOM
            $savedVBOM[$secPath] = $curVal
            Set-ItemProperty -Path $secPath -Name "AccessVBOM" -Value 1 -Type DWord

            $siReg = "$appRoot\Resiliency\StartupItems"
            if (Test-Path $siReg) { Remove-Item -Path $siReg -Recurse -Force -ErrorAction SilentlyContinue }

            if ($appKey -eq "Excel") {
                $optPath = "$appRoot\Options"
                if (!(Test-Path $optPath)) { New-Item -Path $optPath -Force | Out-Null }
                Set-ItemProperty -Path $optPath -Name "Font" -Value "Times New Roman" -Type String -ErrorAction SilentlyContinue
            }
        }
    }
}

# Ham VBScript dung chung de sinh 2 UserForm (frmRinSpell & frmRinPageNum) khop 100% Controls
$vbsFormBuilder = @'
Sub BuildRinFixUserForms(vbProj)
    On Error Resume Next
    Dim frmS, ds, c, codeS
    Set frmS = vbProj.VBComponents.Add(3)
    frmS.Name = "frmRinSpell"
    frmS.Properties("Caption") = "RinFix v2.0.0 - Kiem Tra Chinh Ta Tieng Viet"
    frmS.Properties("Width") = 372
    frmS.Properties("Height") = 252
    Set ds = frmS.Designer

    Set c = ds.Controls.Add("Forms.Label.1", "lblTitle", True)
    c.Left = 12: c.Top = 8: c.Width = 340: c.Height = 16: c.Font.Name = "Segoe UI": c.Font.Size = 9: c.Font.Bold = True

    Set c = ds.Controls.Add("Forms.Label.1", "lblStatus", True)
    c.Left = 12: c.Top = 26: c.Width = 340: c.Height = 15: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = ds.Controls.Add("Forms.Label.1", "lblBadCap", True)
    c.Left = 12: c.Top = 46: c.Width = 110: c.Height = 15: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = ds.Controls.Add("Forms.TextBox.1", "txtBadWord", True)
    c.Left = 126: c.Top = 44: c.Width = 226: c.Height = 20: c.Locked = True: c.Font.Name = "Times New Roman": c.Font.Size = 11: c.Font.Bold = True

    Set c = ds.Controls.Add("Forms.Label.1", "lblReason", True)
    c.Left = 12: c.Top = 68: c.Width = 340: c.Height = 28: c.Font.Name = "Segoe UI": c.Font.Size = 8.5

    Set c = ds.Controls.Add("Forms.Label.1", "lblFixCap", True)
    c.Left = 12: c.Top = 102: c.Width = 110: c.Height = 15: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = ds.Controls.Add("Forms.TextBox.1", "txtReplace", True)
    c.Left = 126: c.Top = 100: c.Width = 226: c.Height = 22: c.Font.Name = "Times New Roman": c.Font.Size = 11

    Set c = ds.Controls.Add("Forms.CommandButton.1", "btnPrev", True)
    c.Left = 12: c.Top = 132: c.Width = 166: c.Height = 26: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = ds.Controls.Add("Forms.CommandButton.1", "btnNext", True)
    c.Left = 186: c.Top = 132: c.Width = 166: c.Height = 26: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = ds.Controls.Add("Forms.CommandButton.1", "btnApplyFix", True)
    c.Left = 12: c.Top = 164: c.Width = 110: c.Height = 26: c.Font.Name = "Segoe UI": c.Font.Size = 9: c.Font.Bold = True

    Set c = ds.Controls.Add("Forms.CommandButton.1", "btnIgnore", True)
    c.Left = 127: c.Top = 164: c.Width = 72: c.Height = 26: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = ds.Controls.Add("Forms.CommandButton.1", "btnRescan", True)
    c.Left = 204: c.Top = 164: c.Width = 72: c.Height = 26: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = ds.Controls.Add("Forms.CommandButton.1", "btnClose", True)
    c.Left = 281: c.Top = 164: c.Width = 71: c.Height = 26: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = ds.Controls.Add("Forms.Label.1", "lblCopyright", True)
    c.Left = 12: c.Top = 198: c.Width = 340: c.Height = 16: c.Font.Name = "Segoe UI": c.Font.Size = 8

    codeS = "Option Explicit" & vbCrLf & _
            "Private Sub UserForm_Initialize(): FormSpell_OnInit Me: End Sub" & vbCrLf & _
            "Private Sub btnPrev_Click(): FormSpell_Move -1: End Sub" & vbCrLf & _
            "Private Sub btnNext_Click(): FormSpell_Move 1: End Sub" & vbCrLf & _
            "Private Sub btnApplyFix_Click(): FormSpell_ApplyManualFix: End Sub" & vbCrLf & _
            "Private Sub btnIgnore_Click(): FormSpell_IgnoreCurrent: End Sub" & vbCrLf & _
            "Private Sub btnRescan_Click(): FormSpell_Rescan: End Sub" & vbCrLf & _
            "Private Sub btnClose_Click(): Me.Hide: End Sub"
    If frmS.CodeModule.CountOfLines > 0 Then frmS.CodeModule.DeleteLines 1, frmS.CodeModule.CountOfLines
    frmS.CodeModule.AddFromString codeS

    ' --- Form 2: frmRinPageNum ---
    Dim frmP, dp, codeP
    Set frmP = vbProj.VBComponents.Add(3)
    frmP.Name = "frmRinPageNum"
    frmP.Properties("Caption") = "RinFix v2.0.0 - Tuy Chinh Danh Dau So Trang"
    frmP.Properties("Width") = 396
    frmP.Properties("Height") = 344
    Set dp = frmP.Designer

    Set c = dp.Controls.Add("Forms.Label.1", "lblTitle", True)
    c.Left = 12: c.Top = 8: c.Width = 364: c.Height = 16: c.Font.Name = "Segoe UI": c.Font.Size = 9.5: c.Font.Bold = True

    Set c = dp.Controls.Add("Forms.Label.1", "lblVPos", True)
    c.Left = 12: c.Top = 30: c.Width = 360: c.Height = 15: c.Font.Name = "Segoe UI": c.Font.Size = 9: c.Font.Bold = True

    Set c = dp.Controls.Add("Forms.OptionButton.1", "optTop", True)
    c.Left = 18: c.Top = 46: c.Width = 165: c.Height = 18: c.GroupName = "grpVPos": c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.OptionButton.1", "optBottom", True)
    c.Left = 195: c.Top = 46: c.Width = 175: c.Height = 18: c.GroupName = "grpVPos": c.Value = True: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.Label.1", "lblHPos", True)
    c.Left = 12: c.Top = 68: c.Width = 360: c.Height = 15: c.Font.Name = "Segoe UI": c.Font.Size = 9: c.Font.Bold = True

    Set c = dp.Controls.Add("Forms.OptionButton.1", "optLeft", True)
    c.Left = 18: c.Top = 84: c.Width = 95: c.Height = 18: c.GroupName = "grpHPos": c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.OptionButton.1", "optCenter", True)
    c.Left = 135: c.Top = 84: c.Width = 95: c.Height = 18: c.GroupName = "grpHPos": c.Value = True: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.OptionButton.1", "optRight", True)
    c.Left = 250: c.Top = 84: c.Width = 110: c.Height = 18: c.GroupName = "grpHPos": c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.Label.1", "lblFmt", True)
    c.Left = 12: c.Top = 108: c.Width = 130: c.Height = 16: c.Font.Name = "Segoe UI": c.Font.Size = 9: c.Font.Bold = True

    Set c = dp.Controls.Add("Forms.ComboBox.1", "cmbFormat", True)
    c.Left = 150: c.Top = 106: c.Width = 222: c.Height = 20: c.Style = 2: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.Label.1", "lblStartPhys", True)
    c.Left = 12: c.Top = 134: c.Width = 215: c.Height = 16: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.TextBox.1", "txtStartPhys", True)
    c.Left = 235: c.Top = 132: c.Width = 50: c.Height = 19: c.Text = "1": c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.Label.1", "lblStartNum", True)
    c.Left = 12: c.Top = 156: c.Width = 215: c.Height = 16: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.TextBox.1", "txtStartNum", True)
    c.Left = 235: c.Top = 154: c.Width = 50: c.Height = 19: c.Text = "0": c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.Label.1", "lblFilter", True)
    c.Left = 12: c.Top = 180: c.Width = 360: c.Height = 16: c.Font.Name = "Segoe UI": c.Font.Size = 9: c.Font.Bold = True

    Set c = dp.Controls.Add("Forms.OptionButton.1", "optFilterNone", True)
    c.Left = 18: c.Top = 196: c.Width = 350: c.Height = 17: c.GroupName = "grpFilter": c.Value = True: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.OptionButton.1", "optFilterHide", True)
    c.Left = 18: c.Top = 213: c.Width = 350: c.Height = 17: c.GroupName = "grpFilter": c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.OptionButton.1", "optFilterOnly", True)
    c.Left = 18: c.Top = 230: c.Width = 350: c.Height = 17: c.GroupName = "grpFilter": c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.Label.1", "lblPageList", True)
    c.Left = 18: c.Top = 250: c.Width = 200: c.Height = 16: c.Font.Name = "Segoe UI": c.Font.Size = 8.5

    Set c = dp.Controls.Add("Forms.TextBox.1", "txtPageList", True)
    c.Left = 222: c.Top = 248: c.Width = 150: c.Height = 19: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.CheckBox.1", "chkClearOld", True)
    c.Left = 18: c.Top = 270: c.Width = 350: c.Height = 17: c.Value = True: c.Font.Name = "Segoe UI": c.Font.Size = 8.5

    Set c = dp.Controls.Add("Forms.CommandButton.1", "btnApply", True)
    c.Left = 12: c.Top = 290: c.Width = 140: c.Height = 26: c.Font.Name = "Segoe UI": c.Font.Size = 9: c.Font.Bold = True

    Set c = dp.Controls.Add("Forms.CommandButton.1", "btnClearAll", True)
    c.Left = 160: c.Top = 290: c.Width = 120: c.Height = 26: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.CommandButton.1", "btnClose", True)
    c.Left = 288: c.Top = 290: c.Width = 84: c.Height = 26: c.Font.Name = "Segoe UI": c.Font.Size = 9

    Set c = dp.Controls.Add("Forms.Label.1", "lblCopyright", True)
    c.Left = 12: c.Top = 320: c.Width = 364: c.Height = 14: c.Font.Name = "Segoe UI": c.Font.Size = 8

    codeP = "Option Explicit" & vbCrLf & _
            "Private Sub UserForm_Initialize(): FormPageNum_OnInit Me: End Sub" & vbCrLf & _
            "Private Sub btnApply_Click(): FormPageNum_Apply: End Sub" & vbCrLf & _
            "Private Sub btnClearAll_Click(): FormPageNum_ClearAll: End Sub" & vbCrLf & _
            "Private Sub btnClose_Click(): Me.Hide: End Sub"
    If frmP.CodeModule.CountOfLines > 0 Then frmP.CodeModule.DeleteLines 1, frmP.CodeModule.CountOfLines
    frmP.CodeModule.AddFromString codeP
    Err.Clear
End Sub
'@

function Inject-CustomUIRibbon([string]$OpenXmlPackagePath, [string]$RibbonXmlFile, [string]$RelId) {
    for ($w = 0; $w -lt 28; $w++) {
        $fs = $null
        try {
            $fs = [System.IO.File]::Open($OpenXmlPackagePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
            $fs.Dispose()
            break
        } catch {
            if ($fs) { try { $fs.Dispose() } catch {} }
            Start-Sleep -Milliseconds 250
        }
    }

    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $ribbonContent = [System.IO.File]::ReadAllText($RibbonXmlFile, [System.Text.Encoding]::UTF8)

    $zip = [System.IO.Compression.ZipFile]::Open($OpenXmlPackagePath, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        $existingUi = $zip.GetEntry("customUI/customUI14.xml")
        if ($existingUi) { $existingUi.Delete() }
        $uiEntry = $zip.CreateEntry("customUI/customUI14.xml")
        $sw = New-Object System.IO.StreamWriter($uiEntry.Open(), $utf8NoBom)
        try { $sw.Write($ribbonContent) } finally { $sw.Dispose() }

        $relsEntry = $zip.GetEntry("_rels/.rels")
        $sr = New-Object System.IO.StreamReader($relsEntry.Open(), [System.Text.Encoding]::UTF8)
        try { $relsXml = $sr.ReadToEnd() } finally { $sr.Dispose() }

        $relTag = "<Relationship Id=`"$RelId`" Type=`"http://schemas.microsoft.com/office/2007/relationships/ui/extensibility`" Target=`"customUI/customUI14.xml`"/>"
        if ($relsXml -notlike '*customUI/customUI14.xml*') {
            $relsXml = $relsXml -replace '</Relationships>', ($relTag + '</Relationships>')
            $relsEntry.Delete()
            $newRels = $zip.CreateEntry("_rels/.rels")
            $sw2 = New-Object System.IO.StreamWriter($newRels.Open(), $utf8NoBom)
            try { $sw2.Write($relsXml) } finally { $sw2.Dispose() }
        }

        $ctEntry = $zip.GetEntry("[Content_Types].xml")
        if ($ctEntry) {
            $srCt = New-Object System.IO.StreamReader($ctEntry.Open(), [System.Text.Encoding]::UTF8)
            try { $ctXml = $srCt.ReadToEnd() } finally { $srCt.Dispose() }
            if ($ctXml -notlike '*Extension="xml"*') {
                $ctXml = $ctXml -replace '</Types>', '<Default Extension="xml" ContentType="application/xml"/></Types>'
                $ctEntry.Delete()
                $newCt = $zip.CreateEntry("[Content_Types].xml")
                $swCt = New-Object System.IO.StreamWriter($newCt.Open(), $utf8NoBom)
                try { $swCt.Write($ctXml) } finally { $swCt.Dispose() }
            }
        }
    }
    finally {
        $zip.Dispose()
    }
}

$excelOk = $false
$wordOk  = $false

try {
    # ==========================================================================
    # [2/5] BIEN DICH & CAI DAT RINEXCEL FIX (.XLAM)
    # ==========================================================================
    Write-Host "[2/5] Dang bien dich va cai dat Add-in Excel (RinExcelFix.xlam)..." -ForegroundColor White
    $stageXlam = Join-Path $stageDir "RinExcelFix.xlam"
    $xlFlag    = Join-Path $stageDir "xl_ok.flag"
    $xlVbsPath = Join-Path $stageDir "compile_excel.vbs"

    $vbsExcel = @"
Option Explicit
Dim args, sDir, outXlam, okFlag
Set args = WScript.Arguments
sDir    = args(0)
outXlam = args(1)
okFlag  = args(2)

Dim fso, xlApp, wb, ts
Set fso = CreateObject("Scripting.FileSystemObject")
On Error Resume Next
Set xlApp = CreateObject("Excel.Application")
If Err.Number <> 0 Or xlApp Is Nothing Then WScript.Quit 2

xlApp.AutomationSecurity = 3: Err.Clear
xlApp.DisplayAlerts = False: Err.Clear
xlApp.EnableEvents = False: Err.Clear
xlApp.Visible = False: Err.Clear
xlApp.StandardFont = "Times New Roman": Err.Clear

Set wb = xlApp.Workbooks.Add()
If Err.Number <> 0 Or wb Is Nothing Then xlApp.Quit: WScript.Quit 2

wb.VBProject.VBComponents.Import sDir & "\modRinCore.bas"
wb.VBProject.VBComponents.Import sDir & "\modRinSpellVN.bas"
wb.VBProject.VBComponents.Import sDir & "\clsExcelAppEvents.cls"
wb.VBProject.VBComponents.Import sDir & "\modRinExcelFix.bas"
wb.VBProject.VBComponents.Import sDir & "\modRinExcelForms.bas"
If Err.Number <> 0 Then wb.Close False: xlApp.Quit: WScript.Quit 3

BuildRinFixUserForms wb.VBProject

If fso.FileExists(outXlam) Then fso.DeleteFile outXlam, True
Err.Clear
wb.IsAddin = True
wb.SaveAs outXlam, 55
If Err.Number <> 0 Then wb.Close False: xlApp.Quit: WScript.Quit 4

wb.Saved = True
wb.Close False
xlApp.Quit
If fso.FileExists(outXlam) Then
    Set ts = fso.CreateTextFile(okFlag, True, False)
    ts.Write "OK": ts.Close
End If
WScript.Quit 0

$vbsFormBuilder
"@
    [System.IO.File]::WriteAllText($xlVbsPath, $vbsExcel, [System.Text.Encoding]::ASCII)
    $pXl = Start-Process -FilePath "cscript.exe" -ArgumentList @("//Nologo", "`"$xlVbsPath`"", "`"$stageDir`"", "`"$stageXlam`"", "`"$xlFlag`"") -NoNewWindow -PassThru
    $null = $pXl.Handle
    if (!$pXl.WaitForExit(35000)) {
        try { $pXl.Kill() } catch {}
        Stop-Process -Name "EXCEL" -Force -ErrorAction SilentlyContinue
    }

    if ((Test-Path -LiteralPath $stageXlam) -and (Test-Path -LiteralPath $xlFlag)) {
        Inject-CustomUIRibbon -OpenXmlPackagePath $stageXlam -RibbonXmlFile $xlXml -RelId "rIdRinExcelUI20"
        $addInsDir = Join-Path $env:APPDATA "Microsoft\AddIns"
        if (!(Test-Path -LiteralPath $addInsDir)) { New-Item -Path $addInsDir -ItemType Directory -Force | Out-Null }
        $destXlam = Join-Path $addInsDir "RinExcelFix.xlam"
        Copy-Item -LiteralPath $stageXlam -Destination $destXlam -Force
        Unblock-File -LiteralPath $destXlam -ErrorAction SilentlyContinue
        Copy-Item -LiteralPath $stageXlam -Destination (Join-Path $distDir "RinExcelFix.xlam") -Force -ErrorAction SilentlyContinue

        $regVbsPath = Join-Path $stageDir "reg_excel.vbs"
        $vbsReg = @'
On Error Resume Next
Dim xl, wb, ai
Set xl = CreateObject("Excel.Application")
If Not xl Is Nothing Then
    xl.Visible = False: xl.DisplayAlerts = False: xl.AutomationSecurity = 3
    Set wb = xl.Workbooks.Add()
    Set ai = xl.AddIns.Add(WScript.Arguments(0), False)
    If Not ai Is Nothing Then ai.Installed = True
    If Not wb Is Nothing Then wb.Close False
    xl.Quit
End If
'@
        [System.IO.File]::WriteAllText($regVbsPath, $vbsReg, [System.Text.Encoding]::ASCII)
        $pReg = Start-Process -FilePath "cscript.exe" -ArgumentList @("//Nologo", "`"$regVbsPath`"", "`"$destXlam`"") -NoNewWindow -PassThru
        $null = $pReg.Handle
        [void]$pReg.WaitForExit(20000)
        $excelOk = $true
        Write-Host "      -> Cai dat RinExcelFix.xlam THANH CONG!" -ForegroundColor Green
    } else {
        Write-Host "      -> [CANH BAO] Khong tim thay hoac khong bien dich duoc Excel COM tren may nay." -ForegroundColor Yellow
    }

    # ==========================================================================
    # [3/5] BIEN DICH & CAI DAT RINWORD FIX (.DOTM)
    # ==========================================================================
    Write-Host "[3/5] Dang bien dich va cai dat Add-in Word (RinWordFix.dotm)..." -ForegroundColor White
    $stageDotm = Join-Path $stageDir "RinWordFix.dotm"
    $wdStartupFile = Join-Path $stageDir "word_startup.txt"
    $wdFlag    = Join-Path $stageDir "wd_ok.flag"
    $wdVbsPath = Join-Path $stageDir "compile_word.vbs"

    $vbsWord = @"
Option Explicit
Dim args, sDir, outDotm, startupTxt, okFlag
Set args = WScript.Arguments
sDir       = args(0)
outDotm    = args(1)
startupTxt = args(2)
okFlag     = args(3)

Dim fso, wdApp, doc, sp, ts
Set fso = CreateObject("Scripting.FileSystemObject")
On Error Resume Next
Set wdApp = CreateObject("Word.Application")
If Err.Number <> 0 Or wdApp Is Nothing Then WScript.Quit 2

wdApp.AutomationSecurity = 3: Err.Clear
wdApp.DisplayAlerts = 0: Err.Clear
wdApp.Visible = False: Err.Clear

sp = wdApp.Options.DefaultFilePath(8)
If Err.Number = 0 And Len(Trim(sp)) > 3 Then
    Set ts = fso.CreateTextFile(startupTxt, True, True)
    ts.Write Trim(sp): ts.Close
End If
Err.Clear

Set doc = wdApp.Documents.Add()
If Err.Number <> 0 Or doc Is Nothing Then wdApp.Quit 0: WScript.Quit 2

doc.VBProject.VBComponents.Import sDir & "\modRinCore.bas"
doc.VBProject.VBComponents.Import sDir & "\modRinSpellVN.bas"
doc.VBProject.VBComponents.Import sDir & "\clsWordAppEvents.cls"
doc.VBProject.VBComponents.Import sDir & "\modRinWordFix.bas"
doc.VBProject.VBComponents.Import sDir & "\modRinWordForms.bas"
If Err.Number <> 0 Then doc.Close 0: wdApp.NormalTemplate.Saved = True: wdApp.Quit 0: WScript.Quit 3

BuildRinFixUserForms doc.VBProject

If fso.FileExists(outDotm) Then fso.DeleteFile outDotm, True
Err.Clear
doc.SaveAs2 outDotm, 15
If Err.Number <> 0 Then Err.Clear: doc.SaveAs outDotm, 15
If Err.Number <> 0 Then doc.Close 0: wdApp.NormalTemplate.Saved = True: wdApp.Quit 0: WScript.Quit 4

doc.Saved = True
wdApp.NormalTemplate.Saved = True
doc.Close 0
wdApp.Quit 0

If fso.FileExists(outDotm) Then
    Set ts = fso.CreateTextFile(okFlag, True, False)
    ts.Write "OK": ts.Close
End If
WScript.Quit 0

$vbsFormBuilder
"@
    [System.IO.File]::WriteAllText($wdVbsPath, $vbsWord, [System.Text.Encoding]::ASCII)
    $pWd = Start-Process -FilePath "cscript.exe" -ArgumentList @("//Nologo", "`"$wdVbsPath`"", "`"$stageDir`"", "`"$stageDotm`"", "`"$wdStartupFile`"", "`"$wdFlag`"") -NoNewWindow -PassThru
    $null = $pWd.Handle
    if (!$pWd.WaitForExit(35000)) {
        try { $pWd.Kill() } catch {}
        Stop-Process -Name "WINWORD" -Force -ErrorAction SilentlyContinue
    }

    if ((Test-Path -LiteralPath $stageDotm) -and (Test-Path -LiteralPath $wdFlag)) {
        Inject-CustomUIRibbon -OpenXmlPackagePath $stageDotm -RibbonXmlFile $wdXml -RelId "rIdRinWordUI20"
        $startupDir = Join-Path $env:APPDATA "Microsoft\Word\STARTUP"
        if (Test-Path -LiteralPath $wdStartupFile) {
            $det = [System.IO.File]::ReadAllText($wdStartupFile, [System.Text.Encoding]::Unicode).Trim()
            if ($det.Length -gt 3) { $startupDir = $det }
        }
        if (!(Test-Path -LiteralPath $startupDir)) { New-Item -Path $startupDir -ItemType Directory -Force | Out-Null }
        $destDotm = Join-Path $startupDir "RinWordFix.dotm"
        Copy-Item -LiteralPath $stageDotm -Destination $destDotm -Force
        Unblock-File -LiteralPath $destDotm -ErrorAction SilentlyContinue
        Copy-Item -LiteralPath $stageDotm -Destination (Join-Path $distDir "RinWordFix.dotm") -Force -ErrorAction SilentlyContinue
        $wordOk = $true
        Write-Host "      -> Cai dat RinWordFix.dotm THANH CONG!" -ForegroundColor Green
    } else {
        Write-Host "      -> [CANH BAO] Khong tim thay hoac khong bien dich duoc Word COM tren may nay." -ForegroundColor Yellow
    }
}
finally {
    foreach ($rp in $savedVBOM.Keys) {
        if ($null -eq $savedVBOM[$rp]) {
            Remove-ItemProperty -Path $rp -Name "AccessVBOM" -ErrorAction SilentlyContinue
        } else {
            Set-ItemProperty -Path $rp -Name "AccessVBOM" -Value $savedVBOM[$rp] -Type DWord
        }
    }
    Remove-Item -LiteralPath $stageDir -Recurse -Force -ErrorAction SilentlyContinue
}

# ==============================================================================
# [4/5] CAI DAT TRINH AUTO-UPDATE GITHUB CO DINH TAI %LOCALAPPDATA%\RinFix\tools
# ==============================================================================
Write-Host "[4/5] Dang cai dat bo cong cu Auto-Update GitHub truc tiep..." -ForegroundColor White
New-Item -Path $localTools -ItemType Directory -Force | Out-Null
Copy-Item -LiteralPath (Join-Path $toolsDir "Install_RinFix.ps1")   -Destination (Join-Path $localTools "Install_RinFix.ps1") -Force
Copy-Item -LiteralPath (Join-Path $toolsDir "Uninstall_RinFix.ps1") -Destination (Join-Path $localTools "Uninstall_RinFix.ps1") -Force
Copy-Item -LiteralPath (Join-Path $toolsDir "Update_RinFix.ps1")    -Destination (Join-Path $localTools "Update_RinFix.ps1") -Force
Copy-Item -LiteralPath $verFile -Destination (Join-Path $localAppRoot "VERSION") -Force

$regCfgPath = "HKCU:\Software\VB and VBA Program Settings\RinFix\Config"
if (!(Test-Path $regCfgPath)) { New-Item -Path $regCfgPath -Force | Out-Null }
Set-ItemProperty -Path $regCfgPath -Name "InstalledVersion" -Value $appVer -Type String
Set-ItemProperty -Path $regCfgPath -Name "InstallRoot" -Value $localAppRoot -Type String

Write-Host "[5/5] Hoan tat kiem tra he thong!" -ForegroundColor White
if (!$excelOk -and !$wordOk) {
    Write-Host ""
    Write-Host "[LOI] Khong cai dat duoc vao Word va Excel. Hay kiem tra Microsoft Office da duoc cai tren may chua!" -ForegroundColor Red
    exit 1
}

Write-Host ""
Write-Host "==============================================================" -ForegroundColor Green
Write-Host "  CAI DAT RINFIX SUITE v$appVer HOAN TAT!                      " -ForegroundColor Green
if ($excelOk) { Write-Host "  - Excel Add-in : Tab [RinExcel Fix] da san sang" -ForegroundColor White }
if ($wordOk)  { Write-Host "  - Word Add-in  : Tab [RinWord Fix] da san sang" -ForegroundColor White }
Write-Host "  - Phong mac dinh: Times New Roman (co bang xac nhan dong bo)" -ForegroundColor White
Write-Host "  - GitHub Update : $localTools\Update_RinFix.ps1" -ForegroundColor White
Write-Host "  (C) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai" -ForegroundColor Cyan
Write-Host "==============================================================" -ForegroundColor Green
