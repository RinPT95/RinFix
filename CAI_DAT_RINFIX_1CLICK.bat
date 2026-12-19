@echo off
title Cai Dat RinFix Suite v2.0.0 - Word ^& Excel Add-in
cd /d "%~dp0"
echo ==============================================================
echo   RINFIX SUITE v2.0.0 - BO CAI DAT 1-CLICK (WORD ^& EXCEL)
echo   (C) Tien Pham - BQLDA DTXD Cong trinh Nong nghiep TP Dong Nai
echo ==============================================================
echo.
if not exist "%~dp0tools\Install_RinFix.ps1" goto :MISSING_FILE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0tools\Install_RinFix.ps1"
if errorlevel 1 goto :INSTALL_ERR
echo.
echo [HOAN TAT] Hay mo Microsoft Word hoac Excel de su dung ngay!
pause
exit /b 0

:MISSING_FILE
echo [LOI] Khong tim thay tools\Install_RinFix.ps1!
echo Vui long giai nen TOAN BO tep ZIP truoc khi chay CAI_DAT_RINFIX_1CLICK.bat.
pause
exit /b 1

:INSTALL_ERR
echo.
echo [LOI] Qua trinh cai dat gap su co. Vui long xem thong bao chi tiet phia tren.
pause
exit /b 1
