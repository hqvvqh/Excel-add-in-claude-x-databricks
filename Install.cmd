@echo off
rem Double-click this file to install or update Claude x Databricks. No admin rights needed.
rem Install.cmd -Text shows plain text in place of a window, for scripts.
title Claude x Databricks - install
if exist "%~dp0setup\install.ps1" goto run
echo This file is still inside the ZIP. Right-click the ZIP file, choose "Extract All...",
echo and double-click Install in the new folder.
goto end
:run
echo %* | find /i "-Text" >nul && goto text
start "Claude x Databricks - install" /min powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup\window.ps1" %*
exit /b
:text
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup\install.ps1" %*
:end
echo.
pause
