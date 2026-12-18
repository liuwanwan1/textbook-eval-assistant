@echo off
chcp 65001 >nul
title Eval Auto v2 - Diagnose
cd /d "%~dp0"
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0eval_auto_v2.ps1" -Role Student -Diagnose %*
set "RC=%ERRORLEVEL%"
echo.
echo Finished. Exit code: %RC%
pause
exit /b %RC%
