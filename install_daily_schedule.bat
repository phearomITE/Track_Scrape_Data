@echo off
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\scripts\install_daily_task.ps1" -Time "18:15"
if errorlevel 1 pause

