@echo off
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\scripts\backup_warehouse.ps1"
if errorlevel 1 pause

