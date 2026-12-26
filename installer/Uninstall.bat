@echo off
title Sibling Sheets - Uninstall
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0app\install.ps1" -Uninstall
echo.
pause
