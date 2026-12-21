# ==============================================================================
# RinFix Office Suite v3.1.1 - Trinh Bien Dich & Cai Dat RinExcelFix.xlam (Excel)
# Khac phuc triet de Error 438: VBS chi tao 20 control + toa do L/T/W/H;
# 100% thuoc tinh (Default, Cancel, Style, GroupName, Font, Caption) nam trong VBA!
# ==============================================================================
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"

$toolsDir    = Split-Path -Parent $MyInvocation.MyCommand.Path
$suiteRoot   = Split-Path -Parent $toolsDir
$excelDir    = Join-Path $suiteRoot "excel"
$basFile     = Join-Path $excelDir "modRinExcelFix.bas"
$frmCodeFile = Join-Path $excelDir "frmExcelPageNumbers_code.txt"
$xmlFile     = Join-Path $excelDir "customUI14.xml"
$addInName   = "RinExcelFix.xlam"
$distLocal   = Join-Path $suiteRoot "dist_local"
$localXlam   = Join-Path $distLocal $addInName
$addInsDir   = Join-Path $env:APPDATA "Microsoft\AddIns"
$destXlam    = Join-Path $addInsDir $addInName

$localBase    = if ($env:LOCALAPPDATA -and ($env:LOCALAPPDATA -match '^[\x20-\x7E]+$')) { $env:LOCALAPPDATA } elseif ($env:PUBLIC) { $env:PUBLIC } else { "C:\Users\Public" }
$stageDir     = Join-Path $localBase "RinFix_Excel_BuildTmp"
try {
    $drvLetter = ($stageDir.Substring(0, 1))
    $drvInfo = Get-PSDrive -Name $drvLetter -ErrorAction SilentlyContinue
    if ($drvInfo -and $drvInfo.Free -lt 52428800) {
        $freeMB = [math]::Round($drvInfo.Free / 1MB, 1)
        Write-Host "[LOI O DIA] O ${drvLetter}: chi con $freeMB MB trong (can it nhat 50 MB de bien dich Add-in)!" -ForegroundColor Red
        exit 1
    }
} catch {}
$stageBas     = Join-Path $stageDir "modRinExcelFix.bas"
$stageFrmCode = Join-Path $stageDir "frmExcelPageNumbers_code.txt"
$stageXlam    = Join-Path $stageDir $addInName
$stageOkFlag  = Join-Path $stageDir "worker_ok.flag"
$stageVbs     = Join-Path $stageDir "compile_excel_worker.vbs"
$stageRegVbs  = Join-Path $stageDir "register_excel_addin.vbs"
$stageRegFlag = Join-Path $stageDir "reg_ok.flag"

Write-Host "--------------------------------------------------------------" -ForegroundColor Cyan
Write-Host "  [EXCEL] CAI DAT RINEXCEL FIX v3.1.1 (Can O + Tach + So Trang)" -ForegroundColor Cyan
Write-Host "--------------------------------------------------------------" -ForegroundColor Cyan

if (!(Test-Path -LiteralPath $basFile) -or !(Test-Path -LiteralPath $frmCodeFile) -or !(Test-Path -LiteralPath $xmlFile)) {
    Write-Host "[LOI EXCEL] Thieu tep nguon trong thu muc excel\!" -ForegroundColor Red
    exit 1
}

Write-Host "[1/4] Chuan bi thu muc tam khong dau & quyen AccessVBOM Excel..." -ForegroundColor White
if (Test-Path -LiteralPath $stageDir) { Remove-Item -LiteralPath $stageDir -Recurse -Force -ErrorAction SilentlyContinue }
New-Item -Path $stageDir -ItemType Directory -Force | Out-Null
Copy-Item -LiteralPath $basFile -Destination $stageBas -Force
Copy-Item -LiteralPath (Join-Path $excelDir "modExcelTextTools.bas") -Destination (Join-Path $stageDir "modExcelTextTools.bas") -Force
Copy-Item -LiteralPath (Join-Path $excelDir "modExcelNumberDataTools.bas") -Destination (Join-Path $stageDir "modExcelNumberDataTools.bas") -Force
Copy-Item -LiteralPath (Join-Path $excelDir "modExcelWorkbookPrintTools.bas") -Destination (Join-Path $stageDir "modExcelWorkbookPrintTools.bas") -Force
Copy-Item -LiteralPath $frmCodeFile -Destination $stageFrmCode -Force

$officeVersions = @("16.0", "15.0", "14.0")
$savedVBOM = @{}
foreach ($ver in $officeVersions) {
    $xlRoot = "HKCU:\Software\Microsoft\Office\$ver\Excel"
    if (Test-Path $xlRoot) {
        $secPath = "$xlRoot\Security"
        if (!(Test-Path $secPath)) { New-Item -Path $secPath -Force | Out-Null }
        $curVal = (Get-ItemProperty -Path $secPath -Name "AccessVBOM" -ErrorAction SilentlyContinue).AccessVBOM
        $savedVBOM[$secPath] = $curVal
        Set-ItemProperty -Path $secPath -Name "AccessVBOM" -Value 1 -Type DWord
        $siReg = "$xlRoot\Resiliency\StartupItems"
        if (Test-Path $siReg) { Remove-Item -Path $siReg -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

$vbsCode = @'
Option Explicit
Dim args, basPath, frmCodePath, outXlam, okFlag, showWin
Set args = WScript.Arguments
If args.Count < 5 Then
    WScript.Echo "      [LOI VBS]: Thieu tham so!"
    WScript.Quit 2
End If

basPath     = args(0)
frmCodePath = args(1)
outXlam     = args(2)
okFlag      = args(3)
showWin     = (args(4) = "1")

Dim fso, xlApp, wb, ts, errDesc, fm, dsn, frmSrc
Set fso = CreateObject("Scripting.FileSystemObject")

Sub AddCtrl(designer, progId, ctrlName, l, t, w, h)
    On Error Resume Next
    Dim obj
    Err.Clear
    Set obj = designer.Controls.Add(progId, ctrlName, True)
    If Err.Number <> 0 Or obj Is Nothing Then
        WScript.Echo "      [LOI TAO CONTROL]: " & ctrlName & " (" & progId & ") - " & Err.Description
        Exit Sub
    End If
    obj.Left = l
    obj.Top = t
    obj.Width = w
    obj.Height = h
    Err.Clear
End Sub

On Error Resume Next

WScript.Echo "      -> [2.1] Khoi dong Microsoft Excel..."
Set xlApp = CreateObject("Excel.Application")
If Err.Number <> 0 Or xlApp Is Nothing Then
    WScript.Echo "      [LOI 2.1]: Khong mo duoc Excel.Application - " & Err.Description
    WScript.Quit 2
End If

xlApp.AutomationSecurity = 3
Err.Clear
xlApp.DisplayAlerts = False
Err.Clear
xlApp.EnableEvents = False
Err.Clear
xlApp.Visible = showWin
Err.Clear

WScript.Echo "      -> [2.2] Tao workbook trong..."
Set wb = xlApp.Workbooks.Add()
If Err.Number <> 0 Or wb Is Nothing Then
    errDesc = Err.Description
    WScript.Echo "      [LOI 2.2]: Khong tao duoc workbook - " & errDesc
    xlApp.Quit
    WScript.Quit 2
End If

WScript.Echo "      -> [2.3] Nap 4 module VBA (modRinExcelFix, TextTools, NumberDataTools, WorkbookPrintTools)..."
wb.VBProject.VBComponents.Import basPath
If Err.Number = 0 Then wb.VBProject.VBComponents.Import fso.GetParentFolderName(basPath) & "\modExcelTextTools.bas"
If Err.Number = 0 Then wb.VBProject.VBComponents.Import fso.GetParentFolderName(basPath) & "\modExcelNumberDataTools.bas"
If Err.Number = 0 Then wb.VBProject.VBComponents.Import fso.GetParentFolderName(basPath) & "\modExcelWorkbookPrintTools.bas"
If Err.Number <> 0 Then
    errDesc = "Err " & Err.Number & ": " & Err.Description
    WScript.Echo "      [LOI 2.3]: Khong nap duoc VBA (bat Trust access to VBA project object model) - " & errDesc
    wb.Close False
    xlApp.Quit
    WScript.Quit 3
End If

WScript.Echo "      -> [2.4] Dung hop thoai Danh So Trang In (frmExcelPageNumbers - 20 controls)..."
Set fm = wb.VBProject.VBComponents.Add(3)
If Err.Number <> 0 Or fm Is Nothing Then
    errDesc = Err.Description
    WScript.Echo "      [LOI 2.4]: Khong tao duoc UserForm - " & errDesc
    wb.Close False
    xlApp.Quit
    WScript.Quit 3
End If

fm.Name = "frmExcelPageNumbers"
Err.Clear
fm.Properties("Width") = 384
fm.Properties("Height") = 322
fm.Properties("StartUpPosition") = 1
Err.Clear

Set dsn = fm.Designer
If Err.Number <> 0 Or dsn Is Nothing Then
    errDesc = Err.Description
    WScript.Echo "      [LOI 2.4a]: Khong mo duoc Designer UserForm - " & errDesc
    wb.Close False
    xlApp.Quit
    WScript.Quit 3
End If

' Chi tao 20 control + toa do L/T/W/H (100% Caption, Font, Default, Cancel, Style nam trong VBA UserForm_Initialize!)
AddCtrl dsn, "Forms.Label.1", "lblTitle", 16, 12, 344, 22
AddCtrl dsn, "Forms.Label.1", "lblPos", 16, 44, 104, 20
AddCtrl dsn, "Forms.OptionButton.1", "optPosTop", 126, 42, 114, 22
AddCtrl dsn, "Forms.OptionButton.1", "optPosBottom", 246, 42, 118, 22

AddCtrl dsn, "Forms.Label.1", "lblAlign", 16, 74, 104, 20
AddCtrl dsn, "Forms.OptionButton.1", "optAlignLeft", 126, 72, 68, 22
AddCtrl dsn, "Forms.OptionButton.1", "optAlignCenter", 198, 72, 82, 22
AddCtrl dsn, "Forms.OptionButton.1", "optAlignRight", 284, 72, 80, 22

AddCtrl dsn, "Forms.Label.1", "lblFormat", 16, 106, 104, 20
AddCtrl dsn, "Forms.ComboBox.1", "cboFormat", 126, 103, 236, 24

AddCtrl dsn, "Forms.Label.1", "lblFontSize", 16, 138, 104, 20
AddCtrl dsn, "Forms.ComboBox.1", "cboFontSize", 126, 135, 112, 24
AddCtrl dsn, "Forms.Label.1", "lblStartNum", 246, 138, 68, 20
AddCtrl dsn, "Forms.TextBox.1", "txtStartNum", 316, 135, 46, 24

AddCtrl dsn, "Forms.CheckBox.1", "chkHideFirst", 16, 170, 346, 22
AddCtrl dsn, "Forms.CheckBox.1", "chkAllSheets", 16, 196, 346, 22
AddCtrl dsn, "Forms.Label.1", "lblNote", 16, 222, 346, 18

AddCtrl dsn, "Forms.CommandButton.1", "cmdApply", 16, 248, 128, 30
AddCtrl dsn, "Forms.CommandButton.1", "cmdClear", 152, 248, 116, 30
AddCtrl dsn, "Forms.CommandButton.1", "cmdCancel", 276, 248, 86, 30

If dsn.Controls.Count < 20 Then
    WScript.Echo "      [LOI 2.4b]: Chi tao duoc " & dsn.Controls.Count & "/20 controls!"
    wb.Close False
    xlApp.Quit
    WScript.Quit 3
End If

Err.Clear
Set ts = fso.OpenTextFile(frmCodePath, 1, False)
frmSrc = ts.ReadAll
ts.Close
fm.CodeModule.AddFromString frmSrc
If Err.Number <> 0 Then
    errDesc = Err.Description
    WScript.Echo "      [LOI 2.4c]: Khong ghi duoc code UserForm - " & errDesc
    wb.Close False
    xlApp.Quit
    WScript.Quit 3
End If

WScript.Echo "      -> [2.5] Luu RinExcelFix.xlam va dong Excel an toan..."
If fso.FileExists(outXlam) Then fso.DeleteFile outXlam, True
Err.Clear
wb.IsAddin = True
wb.SaveAs outXlam, 55
If Err.Number <> 0 Then
    errDesc = "Err " & Err.Number & ": " & Err.Description
    WScript.Echo "      [LOI 2.5]: Khong luu duoc .xlam (" & outXlam & ") - " & errDesc
    wb.Close False
    xlApp.Quit
    WScript.Quit 4
End If

wb.Saved = True
Err.Clear
wb.Close False
Err.Clear
xlApp.Quit
Set dsn = Nothing
Set fm = Nothing
Set wb = Nothing
Set xlApp = Nothing

If Not fso.FileExists(outXlam) Then
    WScript.Echo "      [LOI 2.5b]: Tep .xlam khong ton tai sau khi luu!"
    WScript.Quit 5
End If

Set ts = fso.CreateTextFile(okFlag, True, False)
ts.Write "OK"
ts.Close
WScript.Quit 0
'@
[System.IO.File]::WriteAllText($stageVbs, $vbsCode, [System.Text.Encoding]::ASCII)

function Invoke-ExcelCompile([bool]$VisibleMode, [int]$TimeoutSec) {
    if (Test-Path -LiteralPath $stageXlam)   { Remove-Item -LiteralPath $stageXlam -Force -ErrorAction SilentlyContinue }
    if (Test-Path -LiteralPath $stageOkFlag) { Remove-Item -LiteralPath $stageOkFlag -Force -ErrorAction SilentlyContinue }
    $visFlag = if ($VisibleMode) { "1" } else { "0" }
    $argList = @("//Nologo", "`"$stageVbs`"", "`"$stageBas`"", "`"$stageFrmCode`"", "`"$stageXlam`"", "`"$stageOkFlag`"", $visFlag)
    $p = Start-Process -FilePath "cscript.exe" -ArgumentList $argList -NoNewWindow -PassThru
    $null = $p.Handle
    if (!$p.WaitForExit($TimeoutSec * 1000)) {
        try { $p.Kill() } catch {}
        Stop-Process -Name EXCEL -Force -ErrorAction SilentlyContinue
        Start-Sleep -Seconds 1
        return "TIMEOUT"
    }
    $p.WaitForExit()
    $ec = $p.ExitCode
    $hasFile = Test-Path -LiteralPath $stageXlam
    $len = if ($hasFile) { (Get-Item -LiteralPath $stageXlam).Length } else { 0 }
    $hasFlag = Test-Path -LiteralPath $stageOkFlag
    if ($hasFile -and $len -gt 2000 -and ($hasFlag -or $ec -eq 0)) { return "OK" }
    Write-Host "      [CHUAN DOAN EXCEL] ExitCode=$ec | File=$hasFile | Size=$len B | OKFlag=$hasFlag" -ForegroundColor DarkYellow
    return "ERROR"
}

$res = "ERROR"
try {
    Write-Host "[2/4] Bien dich RinExcelFix.xlam (toi da 25 giay)..." -ForegroundColor White
    $res = Invoke-ExcelCompile -VisibleMode $false -TimeoutSec 25
    if ($res -eq "TIMEOUT") {
        Write-Host "[THONG BAO] Excel co hop thoai an. Thu lai voi cua so HIEN THI (45s)..." -ForegroundColor Yellow
        $res = Invoke-ExcelCompile -VisibleMode $true -TimeoutSec 45
    }
}
finally {
    foreach ($rp in $savedVBOM.Keys) {
        if ($null -eq $savedVBOM[$rp]) { Remove-ItemProperty -Path $rp -Name "AccessVBOM" -ErrorAction SilentlyContinue }
        else { Set-ItemProperty -Path $rp -Name "AccessVBOM" -Value $savedVBOM[$rp] -Type DWord }
    }
}

if ($res -ne "OK") {
    Remove-Item -LiteralPath $stageDir -Recurse -Force -ErrorAction SilentlyContinue
    Write-Host "[THAT BAI EXCEL] Bien dich Excel COM that bai ($res)." -ForegroundColor Red
    exit 1
}

for ($w = 0; $w -lt 32; $w++) {
    $fs = $null
    try {
        $fs = [System.IO.File]::Open($stageXlam, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        $fs.Dispose(); break
    } catch {
        if ($fs) { try { $fs.Dispose() } catch {} }
        Start-Sleep -Milliseconds 250
    }
}

Write-Host "[3/4] Nhung Ribbon XML 'RinExcel Fix' vao RinExcelFix.xlam..." -ForegroundColor White
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$ribbonContent = [System.IO.File]::ReadAllText($xmlFile, [System.Text.Encoding]::UTF8)

$zip = [System.IO.Compression.ZipFile]::Open($stageXlam, [System.IO.Compression.ZipArchiveMode]::Update)
try {
    $oldUi = $zip.GetEntry("customUI/customUI14.xml")
    if ($oldUi) { $oldUi.Delete() }
    $uiEntry = $zip.CreateEntry("customUI/customUI14.xml")
    $sw = New-Object System.IO.StreamWriter($uiEntry.Open(), $utf8NoBom)
    try { $sw.Write($ribbonContent) } finally { $sw.Dispose() }

    $relsEntry = $zip.GetEntry("_rels/.rels")
    $sr = New-Object System.IO.StreamReader($relsEntry.Open(), [System.Text.Encoding]::UTF8)
    try { $relsXml = $sr.ReadToEnd() } finally { $sr.Dispose() }
    $relTag = '<Relationship Id="rIdRinCustomUI14" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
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
finally { $zip.Dispose() }

Write-Host "[4/4] Cai dat & kich hoat RinExcelFix.xlam trong Microsoft Excel..." -ForegroundColor White
if (!(Test-Path -LiteralPath $addInsDir)) { New-Item -Path $addInsDir -ItemType Directory -Force | Out-Null }
Copy-Item -LiteralPath $stageXlam -Destination $destXlam -Force
Unblock-File -LiteralPath $destXlam -ErrorAction SilentlyContinue

try {
    if (!(Test-Path -LiteralPath $distLocal)) { New-Item -Path $distLocal -ItemType Directory -Force | Out-Null }
    Copy-Item -LiteralPath $stageXlam -Destination $localXlam -Force
    Unblock-File -LiteralPath $localXlam -ErrorAction SilentlyContinue
} catch {}

$vbsReg = @'
Option Explicit
Dim args, xlamPath, regFlag, xlApp, wb, addin, fso, ts, wsh, envPath
Set args = WScript.Arguments
xlamPath = args(0)
regFlag  = args(1)
Set fso = CreateObject("Scripting.FileSystemObject")
Set wsh = CreateObject("WScript.Shell")
envPath = wsh.ExpandEnvironmentStrings("%APPDATA%") & "\Microsoft\AddIns\RinExcelFix.xlam"
If fso.FileExists(envPath) Then xlamPath = envPath
On Error Resume Next
Set xlApp = CreateObject("Excel.Application")
If Not xlApp Is Nothing Then
    xlApp.Visible = False
    xlApp.DisplayAlerts = False
    xlApp.AutomationSecurity = 3
    Set wb = xlApp.Workbooks.Add()
    Set addin = xlApp.AddIns.Add(xlamPath, False)
    If Not addin Is Nothing Then
        addin.Installed = True
        Set ts = fso.CreateTextFile(regFlag, True, False)
        ts.Write "OK"
        ts.Close
    End If
    If Not wb Is Nothing Then wb.Close False
    xlApp.Quit
End If
WScript.Quit 0
'@
[System.IO.File]::WriteAllText($stageRegVbs, $vbsReg, [System.Text.Encoding]::ASCII)
$pReg = Start-Process -FilePath "cscript.exe" -ArgumentList @("//Nologo", "`"$stageRegVbs`"", "`"$destXlam`"", "`"$stageRegFlag`"") -NoNewWindow -PassThru
$null = $pReg.Handle
if (!$pReg.WaitForExit(20000)) {
    try { $pReg.Kill() } catch {}
    Stop-Process -Name EXCEL -Force -ErrorAction SilentlyContinue
}
$regOk = Test-Path -LiteralPath $stageRegFlag
Remove-Item -LiteralPath $stageDir -Recurse -Force -ErrorAction SilentlyContinue

Write-Host "[THANH CONG EXCEL] Da cai dat RinExcelFix v3.1.1 -> $destXlam" -ForegroundColor Green
if (!$regOk) {
    Write-Host "  [LUU Y] Neu mo Excel chua thay Tab, vao File -> Options -> Add-ins -> Go -> tich RinExcelFix." -ForegroundColor Yellow
}
exit 0
