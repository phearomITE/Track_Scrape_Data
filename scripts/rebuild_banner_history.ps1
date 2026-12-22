$ErrorActionPreference = "Stop"
$project = Split-Path -Parent $PSScriptRoot
Set-Location $project
. "$PSScriptRoot\docker_postgres.ps1"
. "$PSScriptRoot\python_environment.ps1"
Initialize-PythonEnvironment
$python = $script:WarehousePython

Write-Host "Reparsing all saved Banner history with current production rules..." -ForegroundColor Cyan
& $python main.py rebuild_banner_data
Confirm-NativeSuccess "Rebuilding saved Banner details"

Write-Host "Running full Banner warehouse synchronization..." -ForegroundColor Cyan
& "$PSScriptRoot\run_warehouse.ps1" -Full
Confirm-NativeSuccess "Synchronizing the Banner warehouse"

Write-Host "Checking final warehouse status..." -ForegroundColor Cyan
& $python -m warehouse.operations status
Confirm-NativeSuccess "Checking warehouse status"
