@echo off
setlocal
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0run_local_warehouse.ps1" %*
if errorlevel 1 pause
exit /b %errorlevel%
