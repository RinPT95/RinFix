# ==============================================================================
# RinFix Office Suite v3.1.1 - Cong Cu Go Bo Sach Ban Cai Dat Cu (Word & Excel)
#   1. Dong em diu Word & Excel (tranh kich hoat hop thoai Safe Mode)
#   2. Xoa sach moi ban cu RinWordFix*.dotm, RinExcelFix*.xlam & khoa tam ~$*
#   3. Don Registry Excel OPEN* & Add-in Manager + TU DONG DANH SO LAI OPEN/OPEN1...
#   4. Don co Resiliency\StartupItems & DisabledItems cua Word + Excel
#   5. Phat hien Add-in la khac ten (vd goi cu ND30/UserForm1): HOI Y/N va SAO LUU
#      an toan vao thu muc Backup_OldAddIns (hoan tac duoc 100%, khong xoa mu!)
# ==============================================================================
param(
    [ValidateSet("All", "Word", "Excel")]
    [string]$Target = "All",
    [switch]$AskBackupOtherAddIns
)

[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Continue"

$toolsDir  = Split-Path -Parent $MyInvocation.MyCommand.Path
$suiteRoot = Split-Path -Parent $toolsDir
$officeVersions = @("16.0", "15.0", "14.0")

function Stop-OfficeAppGracefully([string]$ProcName, [string]$DisplayName) {
    $procs = Get-Process -Name $ProcName -ErrorAction SilentlyContinue
    if (!$procs) { return }
    Write-Host "  -> Dang dong $DisplayName an toan..." -ForegroundColor Gray
    foreach ($p in $procs) {
        try { if ($p.MainWindowHandle -ne 0) { [void]$p.CloseMainWindow() } } catch {}
    }
    for ($i = 0; $i -lt 10; $i++) {
        Start-Sleep -Milliseconds 400
        if (!(Get-Process -Name $ProcName -ErrorAction SilentlyContinue)) { return }
    }
    Stop-Process -Name $ProcName -Force -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 1
}

function Clean-ExcelOpenRegistry([string]$Ver, [string]$MatchPattern = 'RinExcelFix') {
    $optPath = "HKCU:\Software\Microsoft\Office\$Ver\Excel\Options"
    if (Test-Path $optPath) {
        $props = Get-ItemProperty -Path $optPath -ErrorAction SilentlyContinue
        if ($props) {
            $openKeys = @()
            foreach ($p in $props.PSObject.Properties) {
                if ($p.Name -match '^OPEN(\d*)$') {
                    $idx = if ($Matches[1] -eq "") { 0 } else { [int]$Matches[1] }
                    $openKeys += [PSCustomObject]@{ Name = $p.Name; Order = $idx; Value = [string]$p.Value }
                }
            }
            if ($openKeys.Count -gt 0) {
                $openKeys = $openKeys | Sort-Object Order
                $kept = @()
                $removedCount = 0
                foreach ($item in $openKeys) {
                    if ($item.Value -match $MatchPattern) {
                        $removedCount++
                        Write-Host "     [XOA REGISTRY] Excel $Ver\$($item.Name) = $($item.Value)" -ForegroundColor DarkYellow
                    } else {
                        $kept += $item.Value
                    }
                }
                if ($removedCount -gt 0) {
                    foreach ($item in $openKeys) {
                        Remove-ItemProperty -Path $optPath -Name $item.Name -ErrorAction SilentlyContinue
                    }
                    for ($k = 0; $k -lt $kept.Count; $k++) {
                        $newName = if ($k -eq 0) { "OPEN" } else { "OPEN$k" }
                        Set-ItemProperty -Path $optPath -Name $newName -Value $kept[$k] -Type String
                    }
                }
            }
        }
    }

    $mgrPath = "HKCU:\Software\Microsoft\Office\$Ver\Excel\Add-in Manager"
    if (Test-Path $mgrPath) {
        $mProps = Get-ItemProperty -Path $mgrPath -ErrorAction SilentlyContinue
        if ($mProps) {
            foreach ($p in $mProps.PSObject.Properties) {
                if ($p.Name -notlike "PS*" -and $p.Name -match $MatchPattern) {
                    Remove-ItemProperty -Path $mgrPath -Name $p.Name -ErrorAction SilentlyContinue
                    Write-Host "     [XOA MANAGER] Excel $Ver -> $($p.Name)" -ForegroundColor DarkYellow
                }
            }
        }
    }
}

Write-Host "==============================================================" -ForegroundColor Yellow
Write-Host "  BUOC DON DEP & GO BO SACH CAC BAN CAI DAT CU ($Target)" -ForegroundColor Yellow
Write-Host "==============================================================" -ForegroundColor Yellow

$needWord  = ($Target -eq "All" -or $Target -eq "Word")
$needExcel = ($Target -eq "All" -or $Target -eq "Excel")

if ($needWord)  { Stop-OfficeAppGracefully "WINWORD" "Microsoft Word" }
if ($needExcel) { Stop-OfficeAppGracefully "EXCEL" "Microsoft Excel" }

$otherFound = @()

# 1. Don sach Word STARTUP & Resiliency
if ($needWord) {
    Write-Host "[DON WORD] Dang quet thu muc STARTUP va Registry Word..." -ForegroundColor White
    $wordStartupDirs = New-Object System.Collections.Generic.List[string]
    $defWordStartup = Join-Path $env:APPDATA "Microsoft\Word\STARTUP"
    $wordStartupDirs.Add($defWordStartup)

    foreach ($ver in $officeVersions) {
        $wOpt = "HKCU:\Software\Microsoft\Office\$ver\Word\Options"
        if (Test-Path $wOpt) {
            $customSp = (Get-ItemProperty -Path $wOpt -Name "STARTUP-PATH" -ErrorAction SilentlyContinue)."STARTUP-PATH"
            if ($customSp -and $customSp.Trim().Length -gt 3 -and !$wordStartupDirs.Contains($customSp.Trim())) {
                $wordStartupDirs.Add($customSp.Trim())
            }
        }
        # Xoa co Safe Mode & Add-in bi vo hieu hoa
        foreach ($subKey in @("Resiliency\StartupItems", "Resiliency\DisabledItems")) {
            $rk = "HKCU:\Software\Microsoft\Office\$ver\Word\$subKey"
            if (Test-Path $rk) { Remove-Item -Path $rk -Recurse -Force -ErrorAction SilentlyContinue }
        }
    }

    foreach ($dir in $wordStartupDirs) {
        if (Test-Path -LiteralPath $dir) {
            $files = Get-ChildItem -LiteralPath $dir -File -Force -ErrorAction SilentlyContinue
            foreach ($f in $files) {
                if ($f.Name -match 'RinWordFix' -or $f.Name -match '^\~\$RinWordFix') {
                    Remove-Item -LiteralPath $f.FullName -Force -ErrorAction SilentlyContinue
                    Write-Host "  [DA XOA] $($f.FullName)" -ForegroundColor Green
                } elseif ($f.Extension -in @('.dotm', '.dot', '.dotx') -and $f.Name -notlike '~$*') {
                    $otherFound += [PSCustomObject]@{ App = "Word"; FullPath = $f.FullName; Name = $f.Name }
                }
            }
        }
    }
}

# 2. Don sach Excel AddIns, OPEN* Registry & Resiliency
if ($needExcel) {
    Write-Host "[DON EXCEL] Dang quet thu muc AddIns va Registry Excel..." -ForegroundColor White
    $xlAddInsDir = Join-Path $env:APPDATA "Microsoft\AddIns"
    if (Test-Path -LiteralPath $xlAddInsDir) {
        $files = Get-ChildItem -LiteralPath $xlAddInsDir -File -Force -ErrorAction SilentlyContinue
        foreach ($f in $files) {
            if ($f.Name -match 'RinExcelFix' -or $f.Name -match '^\~\$RinExcelFix') {
                Remove-Item -LiteralPath $f.FullName -Force -ErrorAction SilentlyContinue
                Write-Host "  [DA XOA] $($f.FullName)" -ForegroundColor Green
            } elseif ($f.Extension -in @('.xlam', '.xla') -and $f.Name -notlike '~$*') {
                $otherFound += [PSCustomObject]@{ App = "Excel"; FullPath = $f.FullName; Name = $f.Name }
            }
        }
    }

    foreach ($ver in $officeVersions) {
        Clean-ExcelOpenRegistry $ver
        foreach ($subKey in @("Resiliency\StartupItems", "Resiliency\DisabledItems")) {
            $rk = "HKCU:\Software\Microsoft\Office\$ver\Excel\$subKey"
            if (Test-Path $rk) { Remove-Item -Path $rk -Recurse -Force -ErrorAction SilentlyContinue }
        }
    }
}

# 3. Don thu muc tam build cu trong C:\Users\Public
$publicRoot = if ($env:PUBLIC) { $env:PUBLIC } else { "C:\Users\Public" }
foreach ($tmpName in @("RinWordFix_BuildTmp", "RinExcelFix_BuildTmp", "RinFix_BuildTmp", "RinFix_Word_BuildTmp", "RinFix_Excel_BuildTmp")) {
    if ($env:LOCALAPPDATA) {
        $tpLoc = Join-Path $env:LOCALAPPDATA $tmpName
        if (Test-Path -LiteralPath $tpLoc) { Remove-Item -LiteralPath $tpLoc -Recurse -Force -ErrorAction SilentlyContinue }
    }
    $tp = Join-Path $publicRoot $tmpName
    if (Test-Path -LiteralPath $tp) {
        Remove-Item -LiteralPath $tp -Recurse -Force -ErrorAction SilentlyContinue
    }
}

# 4. Neu phat hien Add-in khac ten (vd goi cu ND30 / UserForm1 gay xung dot) -> Hoi truoc & sao luu an toan!
if ($AskBackupOtherAddIns -and $otherFound.Count -gt 0) {
    Write-Host ""
    Write-Host "[PHAT HIEN ADD-IN KHAC DANG CAI SAN TREN MAY]:" -ForegroundColor Cyan
    foreach ($o in $otherFound) {
        Write-Host "  - [$($o.App)] $($o.Name)  ($($o.FullPath))" -ForegroundColor White
    }
    Write-Host "Neu mot trong cac tep tren la ban cu gay loi UserForm1 / Type mismatch," -ForegroundColor Yellow
    Write-Host "ban co the chuyen tam chung sang thu muc Backup_OldAddIns (khong mat file goc)." -ForegroundColor Yellow
    $ansBackup = Read-Host "Chuyen cac Add-in khac ten nay vao Backup_OldAddIns de tranh xung dot? (Y/N)"
    if ($ansBackup -match "^[Yy]") {
        $stamp = Get-Date -Format "yyyyMMdd_HHmmss"
        $bkDir = Join-Path $suiteRoot ("Backup_OldAddIns\" + $stamp)
        New-Item -Path $bkDir -ItemType Directory -Force | Out-Null
        foreach ($o in $otherFound) {
            try {
                Move-Item -LiteralPath $o.FullPath -Destination (Join-Path $bkDir $o.Name) -Force
                Write-Host "  [DA SAO LUU & GO] $($o.Name) -> $bkDir" -ForegroundColor Green
                if ($o.App -eq "Excel") {
                    $escName = [regex]::Escape($o.Name)
                    foreach ($ver in $officeVersions) { Clean-ExcelOpenRegistry $ver $escName }
                }
            } catch {
                Write-Host "  [CANH BAO] Khong di chuyen duoc $($o.Name): $($_.Exception.Message)" -ForegroundColor Yellow
            }
        }
    } else {
        Write-Host "  -> Giu nguyen cac Add-in khac ten." -ForegroundColor Gray
    }
}

Write-Host "[HOAN TAT DON DEP] Da go bo sach cac ban RinFix cu & don co Safe Mode!" -ForegroundColor Green
Write-Host ""
exit 0
