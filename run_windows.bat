@echo off
setlocal
cd /d "%~dp0"

where py >nul 2>nul
if errorlevel 1 (
  echo ERROR: Python Launcher ^(py^) is not installed.
  echo Install Python 3.11 from python.org and try again.
  pause
  exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
  echo Creating Python 3.11 virtual environment...
  py -3.11 -m venv .venv
  if errorlevel 1 (
    echo ERROR: Python 3.11 is not available. Run: py -0p
    pause
    exit /b 1
  )
)

set "PROJECT_PYTHON=%CD%\.venv\Scripts\python.exe"

"%PROJECT_PYTHON%" -c "import sys; raise SystemExit(0 if sys.version_info[:2] == (3, 11) else 1)"
if errorlevel 1 (
  echo ERROR: The project virtual environment is not Python 3.11.
  echo Delete .venv and recreate it with: py -3.11 -m venv .venv
  pause
  exit /b 1
)

if not exist ".env" copy /y ".env.example" ".env" >nul

REM Ensure required packages are present even when .venv already existed.
"%PROJECT_PYTHON%" -m pip install -q -r requirements.txt
if errorlevel 1 (
  echo ERROR: Failed to install project requirements.
  pause
  exit /b 1
)

"%PROJECT_PYTHON%" -c "import sys; print('Python:', sys.executable); print('Version:', sys.version)"
"%PROJECT_PYTHON%" main.py %*
set RC=%ERRORLEVEL%
echo.
echo Exit code: %RC%
pause
exit /b %RC%
