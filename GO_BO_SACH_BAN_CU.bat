@echo off

chcp 65001 >nul

title Go Bo Sach Add-in Cu - RinFix Office Suite v3.1.1

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0tools\suite_manager.ps1" -Mode Clean

echo.

pause

