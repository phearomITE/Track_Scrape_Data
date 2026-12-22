@echo off
setlocal
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\scripts\rebuild_banner_history.ps1"
if errorlevel 1 (
  echo.
  echo BANNER HISTORY REBUILD FAILED. Review the error above.
  pause
  exit /b 1
)
echo.
echo BANNER HISTORY AND WAREHOUSE REBUILD COMPLETE.
pause
