@echo off
chcp 65001 >nul
title Dong goi bo cai dat V-docx
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Build-Installer.ps1"
echo.
pause
