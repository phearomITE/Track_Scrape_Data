@echo off
setlocal
cd /d "%~dp0"

echo ===================================================
echo   CMFB Calendar 2027 Tracking Scraper
echo ===================================================

set "PYTHON_EXE="

if exist "C:\Users\User\AppData\Local\Programs\Python\Python312\python.exe" (
    set "PYTHON_EXE=C:\Users\User\AppData\Local\Programs\Python\Python312\python.exe"
) else if exist "C:\Users\User\AppData\Local\Programs\Python\Python311\python.exe" (
    set "PYTHON_EXE=C:\Users\User\AppData\Local\Programs\Python\Python311\python.exe"
) else if exist ".venv\Scripts\python.exe" (
    set "PYTHON_EXE=.venv\Scripts\python.exe"
) else (
    set "PYTHON_EXE=python"
)

echo Using Python: %PYTHON_EXE%
echo.

"%PYTHON_EXE%" calendar_scraper.py %*

set RC=%ERRORLEVEL%
echo.
echo Completed with exit code: %RC%
if "%1"=="" pause
exit /b %RC%
