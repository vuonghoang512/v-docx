@echo off
chcp 65001 >nul
title Cai dat V-docx (Word Add-in)
echo ===============================================================
echo   CAI DAT ADD-IN WORD: V-DOCX (100%% OFFLINE)
echo   Tac gia: Nguyen Hoang Vuong - UBKT Dang uy xa Ham Thanh
echo ===============================================================
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-AddIn.ps1" -Action Install
echo.
pause
