@echo off

chcp 65001 >nul

title Day Ma Nguon RinFix v3.1.1 len GitHub (RinPT95/RinFix)

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0tools\push_github.ps1"

echo.

pause

