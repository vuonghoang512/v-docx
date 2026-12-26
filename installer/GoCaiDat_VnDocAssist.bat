@echo off
chcp 65001 >nul
title Go cai dat V-docx (Word Add-in)
echo ===============================================================
echo   GO CAI DAT ADD-IN WORD: V-DOCX
echo ===============================================================
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-AddIn.ps1" -Action Uninstall
echo.
pause
