@echo off
setlocal
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ".\scripts\daily_pipeline.ps1"
set RC=%ERRORLEVEL%
if not "%RC%"=="0" (
  echo DAILY BANNER PIPELINE FAILED. Review logs\daily_*.log
  pause
)
exit /b %RC%
