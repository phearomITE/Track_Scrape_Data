param([switch]$Full)
$ErrorActionPreference = "Stop"
$project = Split-Path -Parent $PSScriptRoot
Set-Location $project
. "$PSScriptRoot\docker_postgres.ps1"
. "$PSScriptRoot\python_environment.ps1"
Initialize-PythonEnvironment
$python = $script:WarehousePython
Start-WarehousePostgres
& $python scripts\test_postgres_connection.py
Confirm-NativeSuccess "Testing PostgreSQL connection"
if ($Full) {
    & $python -m warehouse.etl.run --full
} else {
    & $python -m warehouse.etl.run
}
Confirm-NativeSuccess "Running warehouse ETL"
