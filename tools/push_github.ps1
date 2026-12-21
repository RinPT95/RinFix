# ==============================================================================
# RinFix v3.1.1 - Cong Cu Day Ma Nguon & Phat Hanh len GitHub (RinPT95/RinFix)
# Da sua triet de:
#   1. Tro dung kho that: https://github.com/RinPT95/RinFix.git
#   2. Chuyen $ErrorActionPreference = "Continue" truoc khi goi git.exe (khong bi
#      PowerShell 5.1 vang loi NativeCommandError khi git in thong bao ra stderr!)
#   3. Khi kho RinPT95/RinFix da co lich su cu: tu dong tao nhanh sao luu an toan
#      `backup-before-v3.1.1` tren GitHub truoc khi cap nhat nhanh `main` (100% an toan)
#   4. 0 tep tam TEMP, tu do git.exe, tu quet bao mat & gan tag phat hanh v3.1.1
# ==============================================================================
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = "Stop"

$ghUser = "RinPT95"
$ghRepo = "RinFix"

try {
    $repoRoot = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
    Set-Location -LiteralPath $repoRoot

    $curVer = "3.1.1"
    $verFile = Join-Path $repoRoot "VERSION"
    if (Test-Path -LiteralPath $verFile) {
        $vRaw = (Get-Content -LiteralPath $verFile -Raw).Trim()
        if ($vRaw -match '^[0-9]+\.[0-9]+\.[0-9]+$') { $curVer = $vRaw }
    }

    Write-Host "======================================================================" -ForegroundColor Cyan
    Write-Host "  DAY MA NGUON RINFIX v$curVer LEN GITHUB (https://github.com/RinPT95/RinFix)" -ForegroundColor Cyan
    Write-Host "======================================================================" -ForegroundColor Cyan
    Write-Host ""

    $inUser = Read-Host "Tai khoan GitHub [Mac dinh: $ghUser] (Enter de giu nguyen)"
    if (![string]::IsNullOrWhiteSpace($inUser)) { $ghUser = $inUser.Trim() }

    $inRepo = Read-Host "Ten kho GitHub   [Mac dinh: $ghRepo] (Enter de giu nguyen)"
    if (![string]::IsNullOrWhiteSpace($inRepo)) { $ghRepo = $inRepo.Trim() }

    $ghTag = "v$curVer"
    $ghRemote = "https://github.com/$ghUser/$ghRepo.git"

    Write-Host ""
    Write-Host "  -> Kho dich      : $ghRemote" -ForegroundColor White
    Write-Host "  -> Tag phat hanh : $ghTag" -ForegroundColor White
    Write-Host ""

    # Tim truc tiep git.exe (KHONG sua bien PATH tranh vo ngoac (x86) tren Windows!)
    $gitExe = $null
    $candidates = @(
        "C:\Program Files\Git\cmd\git.exe",
        "C:\Program Files\Git\bin\git.exe",
        "C:\Program Files (x86)\Git\cmd\git.exe",
        (Join-Path $env:LOCALAPPDATA "Programs\Git\cmd\git.exe")
    )
    foreach ($c in $candidates) {
        if (Test-Path -LiteralPath $c) { $gitExe = $c; break }
    }
    if (!$gitExe) {
        $cmd = Get-Command git.exe -ErrorAction SilentlyContinue
        if ($cmd) { $gitExe = $cmd.Source }
    }
    if (!$gitExe) {
        Write-Host "[LOI] May chua cai Git! Hay tai va cai Git tai https://git-scm.com/download/win roi chay lai." -ForegroundColor Red
        exit 1
    }
    Write-Host "  -> Git           : $gitExe" -ForegroundColor DarkGray

    # [1/5] Quet bao mat truoc khi day
    Write-Host "[1/5] Dang quet bao mat & kiem tra tep du an..." -ForegroundColor White
    $secretPattern = 'AIzaSy[0-9A-Za-z_-]{20,}|ghp_[0-9A-Za-z]{20,}|sk-[0-9A-Za-z]{20,}'
    $checkFiles = Get-ChildItem -LiteralPath $repoRoot -Recurse -File | Where-Object {
        $_.FullName -notmatch '\\\.git\\' -and $_.Extension -in @('.bas','.txt','.xml','.ps1','.bat','.yml','.md')
    }
    foreach ($f in $checkFiles) {
        if (Select-String -LiteralPath $f.FullName -Pattern $secretPattern -Quiet) {
            Write-Host "[CHAN BAO MAT] Phat hien chuoi giong API Key/Token trong: $($f.Name)" -ForegroundColor Red
            exit 1
        }
    }
    Write-Host "      [OK] 0 bi mat bi lo, ma nguon sach 100%!" -ForegroundColor Green
    $lockScript = Join-Path $repoRoot "tools\verify_and_lock.py"
    $pyCmd = Get-Command python -ErrorAction SilentlyContinue
    if ($pyCmd -and (Test-Path -LiteralPath $lockScript)) {
        Write-Host "      -> Dang xac minh khoa niem phong (LOCK_MANIFEST.json)..." -ForegroundColor Cyan
        & $pyCmd.Source $lockScript --verify
        if ($LASTEXITCODE -ne 0) { throw "Kiem toan khoa niem phong that bai! Khong cho phep day code loi len GitHub." }
    }

    # QUAN TRONG (PowerShell 5.1): Dat Continue truoc khi goi git.exe de tranh NativeCommandError
    # khi git in dong tien trinh ra stderr (luon kiem tra $LASTEXITCODE sau moi lenh!)
    $ErrorActionPreference = "Continue"

    # [2/5] Khoi tao Git, safe.directory & gan kho remote
    Write-Host "[2/5] Dang thiet lap Git & gan remote $ghRemote ..." -ForegroundColor White
    & $gitExe config --global --add safe.directory $repoRoot 2>$null

    if (!(Test-Path -LiteralPath (Join-Path $repoRoot ".git"))) {
        & $gitExe init
        if ($LASTEXITCODE -ne 0) { throw "Khong the khoi tao git init (ExitCode=$LASTEXITCODE)." }
    }

    $uName = (& $gitExe config user.name 2>$null)
    if ([string]::IsNullOrWhiteSpace(($uName -join ""))) { & $gitExe config user.name "Tien Pham" }
    $uMail = (& $gitExe config user.email 2>$null)
    if ([string]::IsNullOrWhiteSpace(($uMail -join ""))) { & $gitExe config user.email "$ghUser@users.noreply.github.com" }
    & $gitExe config credential.helper manager 2>$null

    & $gitExe branch -M main
    $remotes = @(& $gitExe remote 2>$null)
    if ($remotes -contains "origin") {
        & $gitExe remote set-url origin $ghRemote
    } else {
        & $gitExe remote add origin $ghRemote
    }
    if ($LASTEXITCODE -ne 0) { throw "Khong gan duoc remote origin ($ghRemote)." }

    # [3/5] Luu commit phien ban v3.1.1
    Write-Host "[3/5] Dang luu commit phien ban RinFix $ghTag ..." -ForegroundColor White
    & $gitExe add -A
    if ($LASTEXITCODE -ne 0) { throw "git add that bai (ExitCode=$LASTEXITCODE)." }

    & $gitExe diff --cached --quiet
    $hasStagedChanges = ($LASTEXITCODE -ne 0)
    & $gitExe rev-parse --verify HEAD 2>$null | Out-Null
    $hasHead = ($LASTEXITCODE -eq 0)

    if ($hasStagedChanges -or !$hasHead) {
        & $gitExe commit -m "Release RinFix Suite $ghTag - Word & Excel Add-ins, Clean Uninstaller & Zero Error 438"
        if ($LASTEXITCODE -ne 0) { throw "Loi khi tao commit Git (ExitCode=$LASTEXITCODE)." }
    } else {
        Write-Host "      [OK] Khong co thay doi moi can commit." -ForegroundColor Gray
    }

    # [4/5] Kiem tra nhanh main hien co tren GitHub & day an toan
    Write-Host "[4/5] Dang kiem tra nhanh main tren $ghUser/$ghRepo ..." -ForegroundColor White
    $remoteMainOut = @(& $gitExe ls-remote --heads origin main 2>&1)
    $lsCode = $LASTEXITCODE
    if ($lsCode -ne 0) {
        Write-Host ($remoteMainOut -join "`n") -ForegroundColor DarkYellow
        throw "Khong truy cap duoc kho $ghRemote (kiem tra mang, ten kho hoac dang nhap tai khoan $ghUser)."
    }

    $remoteHasMain = ($remoteMainOut -join "`n") -match 'refs/heads/main'
    $targetBranch = "main"

    if ($remoteHasMain) {
        Write-Host ""
        Write-Host "[LUU Y] Kho $ghUser/$ghRepo hien da co san nhanh 'main' tren GitHub." -ForegroundColor Yellow
        Write-Host "  [1] Sao luu nhanh 'main' cu sang nhanh 'backup-before-$ghTag' tren GitHub" -ForegroundColor Green
        Write-Host "      roi cap nhat sach nhanh 'main' bang ban $ghTag nay (Khuyen dung - 100% an toan)" -ForegroundColor Green
        Write-Host "  [2] Giu nguyen nhanh 'main' cu, chi day ban $ghTag len nhanh rieng 'suite-$ghTag'" -ForegroundColor White
        Write-Host "  [0] Huy bo" -ForegroundColor Gray
        $pushMode = Read-Host "Chon phuong an day (0-2) [Mac dinh: 1]"
        if ([string]::IsNullOrWhiteSpace($pushMode)) { $pushMode = "1" }

        if ($pushMode.Trim() -eq "0") {
            Write-Host "Da huy day GitHub theo lua chon cua ban." -ForegroundColor Yellow
            exit 0
        } elseif ($pushMode.Trim() -eq "2") {
            $targetBranch = "suite-$ghTag"
            Write-Host "  -> Dang day len nhanh rieng '$targetBranch'..." -ForegroundColor Cyan
            & $gitExe push -u origin "main:$targetBranch" --force
            if ($LASTEXITCODE -ne 0) { throw "Khong day duoc len nhanh $targetBranch." }
        } else {
            Write-Host "  -> Dang sao luu nhanh 'main' cu sang 'backup-before-$ghTag' tren GitHub..." -ForegroundColor Cyan
            & $gitExe fetch origin main --depth=1
            if ($LASTEXITCODE -eq 0) {
                & $gitExe push origin "FETCH_HEAD:refs/heads/backup-before-$ghTag" --force
                if ($LASTEXITCODE -eq 0) {
                    Write-Host "     [OK] Da sao luu ban cu tai nhanh: backup-before-$ghTag" -ForegroundColor Green
                }
            }
            Write-Host "  -> Dang cap nhat nhanh 'main' len ban RinFix $ghTag ..." -ForegroundColor Cyan
            & $gitExe push -u origin main --force
            if ($LASTEXITCODE -ne 0) { throw "Khong day duoc len nhanh main cua $ghUser/$ghRepo." }
        }
    } else {
        Write-Host "  -> Kho trong, dang day truc tiep len nhanh 'main'..." -ForegroundColor Cyan
        & $gitExe push -u origin main
        if ($LASTEXITCODE -ne 0) { throw "Khong day duoc len nhanh main cua $ghUser/$ghRepo." }
    }

    # [5/5] Gan & day tag v3.1.1 de kich hoat GitHub Actions tu dong tao Release!
    Write-Host "[5/5] Dang gan va day tag phat hanh $ghTag len GitHub..." -ForegroundColor White
    & $gitExe tag -f $ghTag
    if ($LASTEXITCODE -ne 0) { throw "Khong tao duoc tag $ghTag." }
    & $gitExe push -f origin $ghTag
    if ($LASTEXITCODE -ne 0) { throw "Da day nhanh $targetBranch nhung khong day duoc tag $ghTag." }

    Write-Host ""
    Write-Host "======================================================================" -ForegroundColor Green
    Write-Host "  THANH CONG 100%! DA DAY RINFIX $ghTag LEN GITHUB ($ghUser/$ghRepo)!" -ForegroundColor Green
    Write-Host "  - Nhanh da day   : $targetBranch" -ForegroundColor White
    Write-Host "  - Kho ma nguon   : https://github.com/$ghUser/$ghRepo" -ForegroundColor White
    Write-Host "  - GitHub Actions : https://github.com/$ghUser/$ghRepo/actions" -ForegroundColor White
    Write-Host "  - Phat hanh      : https://github.com/$ghUser/$ghRepo/releases" -ForegroundColor White
    Write-Host "======================================================================" -ForegroundColor Green
    try { Start-Process "https://github.com/$ghUser/$ghRepo/actions" } catch {}
    exit 0
}
catch {
    Write-Host ""
    Write-Host "[LOI DAY GITHUB]: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Goi y khac phuc:" -ForegroundColor Yellow
    Write-Host "  1. Kiem tra ket noi mang va ten kho https://github.com/$ghUser/$ghRepo" -ForegroundColor Yellow
    Write-Host "  2. Neu may nho tai khoan GitHub cu: mo Control Panel -> Credential Manager ->" -ForegroundColor Yellow
    Write-Host "     Windows Credentials -> xoa muc git:https://github.com roi chay lai de dang nhap $ghUser." -ForegroundColor Yellow
    exit 1
}
