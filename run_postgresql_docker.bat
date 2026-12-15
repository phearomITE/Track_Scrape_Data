@echo off
setlocal
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\scripts\setup_windows.ps1"
if errorlevel 1 (
  echo.
  echo SETUP FAILED. Review the error above.
  pause
  exit /b 1
)
echo.
echo SETUP COMPLETE.
pause

