# ==============================================================================
# RinFix Office Suite v3.1.1 - Trinh Bien Dich & Cai Dat RinWordFix.dotm (Word)
# Khac phuc triet de Error 438: VBS chi tao 20 control + toa do L/T/W/H;
# 100% thuoc tinh (Default, Cancel, Style, GroupName, Font, Caption) nam trong VBA!
# ==============================================================================
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"

$toolsDir    = Split-Path -Parent $MyInvocation.MyCommand.Path
$suiteRoot   = Split-Path -Parent $toolsDir
$wordDir     = Join-Path $suiteRoot "word"
$basFile     = Join-Path $wordDir "modRinWordFix.bas"
$frmCodeFile = Join-Path $wordDir "frmWordPageNumbers_code.txt"
$xmlFile     = Join-Path $wordDir "customUI14.xml"
$addInName   = "RinWordFix.dotm"
$distLocal   = Join-Path $suiteRoot "dist_local"
$localDotm   = Join-Path $distLocal $addInName
$startupDir  = Join-Path $env:APPDATA "Microsoft\Word\STARTUP"

$localBase    = if ($env:LOCALAPPDATA -and ($env:LOCALAPPDATA -match '^[\x20-\x7E]+$')) { $env:LOCALAPPDATA } elseif ($env:PUBLIC) { $env:PUBLIC } else { "C:\Users\Public" }
$stageDir     = Join-Path $localBase "RinFix_Word_BuildTmp"
try {
    $drvLetter = ($stageDir.Substring(0, 1))
    $drvInfo = Get-PSDrive -Name $drvLetter -ErrorAction SilentlyContinue
    if ($drvInfo -and $drvInfo.Free -lt 52428800) {
        $freeMB = [math]::Round($drvInfo.Free / 1MB, 1)
        Write-Host "[LOI O DIA] O ${drvLetter}: chi con $freeMB MB trong (can it nhat 50 MB de bien dich Add-in)!" -ForegroundColor Red
        exit 1
    }
} catch {}
$stageBas     = Join-Path $stageDir "modRinWordFix.bas"
$stageFrmCode = Join-Path $stageDir "frmWordPageNumbers_code.txt"
$stageDotm    = Join-Path $stageDir $addInName
$stageStartup = Join-Path $stageDir "startup_path.txt"
$stageOkFlag  = Join-Path $stageDir "worker_ok.flag"
$stageVbs     = Join-Path $stageDir "compile_word_worker.vbs"

Write-Host "--------------------------------------------------------------" -ForegroundColor Cyan
Write-Host "  [WORD] CAI DAT RINWORD FIX v3.1.1 (Bang + Danh So Trang)    " -ForegroundColor Cyan
Write-Host "--------------------------------------------------------------" -ForegroundColor Cyan

if (!(Test-Path -LiteralPath $basFile) -or !(Test-Path -LiteralPath $frmCodeFile) -or !(Test-Path -LiteralPath $xmlFile)) {
    Write-Host "[LOI WORD] Thieu tep nguon trong thu muc word\!" -ForegroundColor Red
    exit 1
}

Write-Host "[1/4] Chuan bi thu muc tam khong dau & quyen AccessVBOM Word..." -ForegroundColor White
if (Test-Path -LiteralPath $stageDir) { Remove-Item -LiteralPath $stageDir -Recurse -Force -ErrorAction SilentlyContinue }
New-Item -Path $stageDir -ItemType Directory -Force | Out-Null
Copy-Item -LiteralPath $basFile -Destination $stageBas -Force
Copy-Item -LiteralPath (Join-Path $wordDir "modWordTextTools.bas") -Destination (Join-Path $stageDir "modWordTextTools.bas") -Force
Copy-Item -LiteralPath (Join-Path $wordDir "modWordSystemTools.bas") -Destination (Join-Path $stageDir "modWordSystemTools.bas") -Force
Copy-Item -LiteralPath $frmCodeFile -Destination $stageFrmCode -Force

$officeVersions = @("16.0", "15.0", "14.0")
$savedVBOM = @{}
foreach ($ver in $officeVersions) {
    $wordRoot = "HKCU:\Software\Microsoft\Office\$ver\Word"
    if (Test-Path $wordRoot) {
        $secPath = "$wordRoot\Security"
        if (!(Test-Path $secPath)) { New-Item -Path $secPath -Force | Out-Null }
        $curVal = (Get-ItemProperty -Path $secPath -Name "AccessVBOM" -ErrorAction SilentlyContinue).AccessVBOM
        $savedVBOM[$secPath] = $curVal
        Set-ItemProperty -Path $secPath -Name "AccessVBOM" -Value 1 -Type DWord
        $siReg = "$wordRoot\Resiliency\StartupItems"
        if (Test-Path $siReg) { Remove-Item -Path $siReg -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

$vbsCode = @'
Option Explicit
Dim args, basPath, frmCodePath, outDotm, startupTxt, okFlag, showWin
Set args = WScript.Arguments
If args.Count < 6 Then
    WScript.Echo "      [LOI VBS]: Thieu tham so!"
    WScript.Quit 2
End If

basPath     = args(0)
frmCodePath = args(1)
outDotm     = args(2)
startupTxt  = args(3)
okFlag      = args(4)
showWin     = (args(5) = "1")

Dim fso, wordApp, doc, sp, ts, errDesc, fm, dsn, frmSrc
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

WScript.Echo "      -> [2.1] Khoi dong Microsoft Word..."
Set wordApp = CreateObject("Word.Application")
If Err.Number <> 0 Or wordApp Is Nothing Then
    WScript.Echo "      [LOI 2.1]: Khong mo duoc Word.Application - " & Err.Description
    WScript.Quit 2
End If

wordApp.AutomationSecurity = 3
Err.Clear
wordApp.DisplayAlerts = 0
Err.Clear
wordApp.Visible = showWin
Err.Clear

sp = ""
sp = wordApp.Options.DefaultFilePath(8)
If Err.Number = 0 And Len(Trim(sp)) > 3 Then
    Set ts = fso.CreateTextFile(startupTxt, True, True)
    ts.Write Trim(sp)
    ts.Close
End If
Err.Clear

WScript.Echo "      -> [2.2] Tao tai lieu mau trong..."
Set doc = wordApp.Documents.Add()
If Err.Number <> 0 Or doc Is Nothing Then
    errDesc = Err.Description
    WScript.Echo "      [LOI 2.2]: Khong tao duoc tai lieu - " & errDesc
    wordApp.Quit 0
    WScript.Quit 2
End If

WScript.Echo "      -> [2.3] Nap 3 module VBA (modRinWordFix, modWordTextTools, modWordSystemTools)..."
doc.VBProject.VBComponents.Import basPath
If Err.Number = 0 Then doc.VBProject.VBComponents.Import fso.GetParentFolderName(basPath) & "\modWordTextTools.bas"
If Err.Number = 0 Then doc.VBProject.VBComponents.Import fso.GetParentFolderName(basPath) & "\modWordSystemTools.bas"
If Err.Number <> 0 Then
    errDesc = "Err " & Err.Number & ": " & Err.Description
    WScript.Echo "      [LOI 2.3]: Khong nap duoc VBA (bat Trust access to VBA project object model) - " & errDesc
    doc.Close 0
    wordApp.NormalTemplate.Saved = True
    wordApp.Quit 0
    WScript.Quit 3
End If

WScript.Echo "      -> [2.4] Dung hop thoai Danh So Trang (frmWordPageNumbers - 20 controls)..."
Set fm = doc.VBProject.VBComponents.Add(3)
If Err.Number <> 0 Or fm Is Nothing Then
    errDesc = Err.Description
    WScript.Echo "      [LOI 2.4]: Khong tao duoc UserForm - " & errDesc
    doc.Close 0
    wordApp.NormalTemplate.Saved = True
    wordApp.Quit 0
    WScript.Quit 3
End If

fm.Name = "frmWordPageNumbers"
Err.Clear
fm.Properties("Width") = 384
fm.Properties("Height") = 322
fm.Properties("StartUpPosition") = 1
Err.Clear

Set dsn = fm.Designer
If Err.Number <> 0 Or dsn Is Nothing Then
    errDesc = Err.Description
    WScript.Echo "      [LOI 2.4a]: Khong mo duoc Designer UserForm - " & errDesc
    doc.Close 0
    wordApp.NormalTemplate.Saved = True
    wordApp.Quit 0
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
AddCtrl dsn, "Forms.CheckBox.1", "chkAllSections", 16, 196, 346, 22
AddCtrl dsn, "Forms.Label.1", "lblNote", 16, 222, 346, 18

AddCtrl dsn, "Forms.CommandButton.1", "cmdApply", 16, 248, 128, 30
AddCtrl dsn, "Forms.CommandButton.1", "cmdClear", 152, 248, 116, 30
AddCtrl dsn, "Forms.CommandButton.1", "cmdCancel", 276, 248, 86, 30

If dsn.Controls.Count < 20 Then
    WScript.Echo "      [LOI 2.4b]: Chi tao duoc " & dsn.Controls.Count & "/20 controls!"
    doc.Close 0
    wordApp.NormalTemplate.Saved = True
    wordApp.Quit 0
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
    doc.Close 0
    wordApp.NormalTemplate.Saved = True
    wordApp.Quit 0
    WScript.Quit 3
End If

WScript.Echo "      -> [2.5] Luu RinWordFix.dotm va dong Word an toan..."
If fso.FileExists(outDotm) Then fso.DeleteFile outDotm, True
Err.Clear
doc.SaveAs2 outDotm, 15
If Err.Number <> 0 Then
    Err.Clear
    doc.SaveAs outDotm, 15
End If
If Err.Number <> 0 Then
    errDesc = "Err " & Err.Number & ": " & Err.Description
    WScript.Echo "      [LOI 2.5]: Khong luu duoc .dotm (" & outDotm & ") - " & errDesc
    doc.Close 0
    wordApp.NormalTemplate.Saved = True
    wordApp.Quit 0
    WScript.Quit 4
End If

doc.Saved = True
wordApp.NormalTemplate.Saved = True
Err.Clear
doc.Close 0
Err.Clear
wordApp.Quit 0
Set dsn = Nothing
Set fm = Nothing
Set doc = Nothing
Set wordApp = Nothing

If Not fso.FileExists(outDotm) Then
    WScript.Echo "      [LOI 2.5b]: Tep .dotm khong ton tai sau khi luu!"
    WScript.Quit 5
End If

Set ts = fso.CreateTextFile(okFlag, True, False)
ts.Write "OK"
ts.Close
WScript.Quit 0
'@
[System.IO.File]::WriteAllText($stageVbs, $vbsCode, [System.Text.Encoding]::ASCII)

function Invoke-WordCompile([bool]$VisibleMode, [int]$TimeoutSec) {
    if (Test-Path -LiteralPath $stageDotm)   { Remove-Item -LiteralPath $stageDotm -Force -ErrorAction SilentlyContinue }
    if (Test-Path -LiteralPath $stageOkFlag) { Remove-Item -LiteralPath $stageOkFlag -Force -ErrorAction SilentlyContinue }
    $visFlag = if ($VisibleMode) { "1" } else { "0" }
    $argList = @("//Nologo", "`"$stageVbs`"", "`"$stageBas`"", "`"$stageFrmCode`"", "`"$stageDotm`"", "`"$stageStartup`"", "`"$stageOkFlag`"", $visFlag)
    $p = Start-Process -FilePath "cscript.exe" -ArgumentList $argList -NoNewWindow -PassThru
    $null = $p.Handle
    if (!$p.WaitForExit($TimeoutSec * 1000)) {
        try { $p.Kill() } catch {}
        Stop-Process -Name WINWORD -Force -ErrorAction SilentlyContinue
        Start-Sleep -Seconds 1
        return "TIMEOUT"
    }
    $p.WaitForExit()
    $ec = $p.ExitCode
    $hasFile = Test-Path -LiteralPath $stageDotm
    $len = if ($hasFile) { (Get-Item -LiteralPath $stageDotm).Length } else { 0 }
    $hasFlag = Test-Path -LiteralPath $stageOkFlag
    if ($hasFile -and $len -gt 2000 -and ($hasFlag -or $ec -eq 0)) { return "OK" }
    Write-Host "      [CHUAN DOAN WORD] ExitCode=$ec | File=$hasFile | Size=$len B | OKFlag=$hasFlag" -ForegroundColor DarkYellow
    return "ERROR"
}

$res = "ERROR"
try {
    Write-Host "[2/4] Bien dich RinWordFix.dotm (toi da 25 giay)..." -ForegroundColor White
    $res = Invoke-WordCompile -VisibleMode $false -TimeoutSec 25
    if ($res -eq "TIMEOUT") {
        Write-Host "[THONG BAO] Word co hop thoai an. Thu lai voi cua so HIEN THI (45s)..." -ForegroundColor Yellow
        $res = Invoke-WordCompile -VisibleMode $true -TimeoutSec 45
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
    Write-Host "[THAT BAI WORD] Bien dich Word COM that bai ($res)." -ForegroundColor Red
    exit 1
}

for ($w = 0; $w -lt 32; $w++) {
    $fs = $null
    try {
        $fs = [System.IO.File]::Open($stageDotm, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        $fs.Dispose(); break
    } catch {
        if ($fs) { try { $fs.Dispose() } catch {} }
        Start-Sleep -Milliseconds 250
    }
}

if (Test-Path -LiteralPath $stageStartup) {
    $det = [System.IO.File]::ReadAllText($stageStartup, [System.Text.Encoding]::Unicode).Trim()
    if ($det.Length -gt 3) { $startupDir = $det }
}

Write-Host "[3/4] Nhung Ribbon XML 'RinWord Fix' vao RinWordFix.dotm..." -ForegroundColor White
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$ribbonContent = [System.IO.File]::ReadAllText($xmlFile, [System.Text.Encoding]::UTF8)

$zip = [System.IO.Compression.ZipFile]::Open($stageDotm, [System.IO.Compression.ZipArchiveMode]::Update)
try {
    $oldUi = $zip.GetEntry("customUI/customUI14.xml")
    if ($oldUi) { $oldUi.Delete() }
    $uiEntry = $zip.CreateEntry("customUI/customUI14.xml")
    $sw = New-Object System.IO.StreamWriter($uiEntry.Open(), $utf8NoBom)
    try { $sw.Write($ribbonContent) } finally { $sw.Dispose() }

    $relsEntry = $zip.GetEntry("_rels/.rels")
    $sr = New-Object System.IO.StreamReader($relsEntry.Open(), [System.Text.Encoding]::UTF8)
    try { $relsXml = $sr.ReadToEnd() } finally { $sr.Dispose() }
    $relTag = '<Relationship Id="rIdRinWordUI14" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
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

Write-Host "[4/4] Cai dat RinWordFix.dotm vao thu muc Word STARTUP..." -ForegroundColor White
$destDotm = Join-Path $startupDir $addInName
if (!(Test-Path -LiteralPath $startupDir)) { New-Item -Path $startupDir -ItemType Directory -Force | Out-Null }
Copy-Item -LiteralPath $stageDotm -Destination $destDotm -Force
Unblock-File -LiteralPath $destDotm -ErrorAction SilentlyContinue

$defStartup = Join-Path $env:APPDATA "Microsoft\Word\STARTUP"
if ($defStartup -ne $startupDir) {
    if (!(Test-Path -LiteralPath $defStartup)) { New-Item -Path $defStartup -ItemType Directory -Force | Out-Null }
    $alt = Join-Path $defStartup $addInName
    try { Copy-Item -LiteralPath $stageDotm -Destination $alt -Force; Unblock-File -LiteralPath $alt -ErrorAction SilentlyContinue } catch {}
}

try {
    if (!(Test-Path -LiteralPath $distLocal)) { New-Item -Path $distLocal -ItemType Directory -Force | Out-Null }
    Copy-Item -LiteralPath $stageDotm -Destination $localDotm -Force
    Unblock-File -LiteralPath $localDotm -ErrorAction SilentlyContinue
} catch {}

Remove-Item -LiteralPath $stageDir -Recurse -Force -ErrorAction SilentlyContinue
Write-Host "[THANH CONG WORD] Da cai dat RinWordFix v3.1.1 -> $destDotm" -ForegroundColor Green
exit 0
