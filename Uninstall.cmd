@echo off
rem Double-click this file to take Claude x Databricks out of Windows.
title Claude x Databricks - uninstall
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup\uninstall.ps1"
echo.
pause
