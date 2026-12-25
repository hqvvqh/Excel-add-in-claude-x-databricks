@echo off
rem Double-click this file to install or update Claude x Databricks. No admin rights needed.
title Claude x Databricks - install
if exist "%~dp0setup\install.ps1" goto run
echo This file is still inside the ZIP. Right-click the ZIP file, choose "Extract All...",
echo and double-click Install in the new folder.
goto end
:run
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup\install.ps1" %*
:end
echo.
pause
