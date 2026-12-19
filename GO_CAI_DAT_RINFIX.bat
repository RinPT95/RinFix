@echo off
title Go Cai Dat RinFix Suite v2.0.0 - Word ^& Excel
cd /d "%~dp0"
if not exist "%~dp0tools\Uninstall_RinFix.ps1" goto :MISSING_FILE
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0tools\Uninstall_RinFix.ps1"
if errorlevel 1 goto :UNINST_ERR
echo.
pause
exit /b 0

:MISSING_FILE
echo [LOI] Khong tim thay tools\Uninstall_RinFix.ps1!
pause
exit /b 1

:UNINST_ERR
echo.
echo [LOI] Khong the go cai dat khi Word hoac Excel dang mo.
pause
exit /b 1
