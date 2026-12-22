function Initialize-PythonEnvironment {
    if (-not (Get-Command py -ErrorAction SilentlyContinue)) {
        throw "Python Launcher was not found. Install Python 3.11 and enable the py launcher."
    }

    $python = Join-Path (Get-Location) ".venv\Scripts\python.exe"
    if (-not (Test-Path $python)) {
        Write-Host "Creating Python 3.11 virtual environment..." -ForegroundColor Cyan
        py -3.11 -m venv .venv
        Confirm-NativeSuccess "Creating Python virtual environment"
        & $python -m pip install --upgrade pip
        Confirm-NativeSuccess "Upgrading pip"
        & $python -m pip install -r requirements.txt -r requirements-warehouse.txt
        Confirm-NativeSuccess "Installing Python packages"
    }
    $script:WarehousePython = $python
}
