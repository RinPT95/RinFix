@echo off

chcp 65001 >nul

title Cai Dat Tron Bo RinFix Office Suite v2.0.2 (Word + Excel)

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0tools\suite_manager.ps1" -Mode Menu

echo.

pause

