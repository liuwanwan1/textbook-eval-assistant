@echo off
chcp 65001 >nul
title Eval Auto v1.0
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0eval_auto.ps1"
echo.
pause