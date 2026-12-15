@echo off
setlocal
cd /d "%~dp0"

echo === Banner Tracking - Windows Setup ===
where py >nul 2>nul
if errorlevel 1 (
  echo ERROR: Python Launcher ^(py^) not found.
  echo Please install Python 3.11 from python.org.
  pause
  exit /b 1
)

echo Available Python installations:
py -0p

echo.
echo Creating Python 3.11 virtual environment...
if not exist ".venv\Scripts\python.exe" py -3.11 -m venv .venv
if errorlevel 1 (
  echo ERROR: Could not create Python 3.11 venv.
  pause
  exit /b 1
)
call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip
pip install -r requirements.txt
if not exist ".env" copy /y ".env.example" ".env" >nul

echo.
echo === Environment ===
python -c "import sys; print(sys.executable); print(sys.version)"
echo.
echo Setup complete.
echo Edit .env, then run run_discover.bat
pause
