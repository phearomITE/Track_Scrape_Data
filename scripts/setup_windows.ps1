$ErrorActionPreference = "Stop"
$project = Split-Path -Parent $PSScriptRoot
Set-Location $project
. "$PSScriptRoot\docker_postgres.ps1"
. "$PSScriptRoot\python_environment.ps1"
if (-not (Test-Path ".env")) { Copy-Item ".env.example" ".env" }
Initialize-PythonEnvironment
$python = $script:WarehousePython
Start-WarehousePostgres
& $python scripts\apply_warehouse_migrations.py
Confirm-NativeSuccess "Applying warehouse SQL migrations"
& $python scripts\test_postgres_connection.py
Confirm-NativeSuccess "Testing PostgreSQL connection"
Write-Host ""
Write-Host "PostgreSQL is ready at 127.0.0.1:5436 / Data_Warehouse" -ForegroundColor Green
Write-Host "First load: .\.venv\Scripts\python.exe -m warehouse.etl.run --full"
