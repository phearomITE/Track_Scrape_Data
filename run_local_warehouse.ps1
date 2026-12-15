param([ValidateSet("full","incremental","status","export-wide","start","stop")][string]$Action="incremental")
$ErrorActionPreference="Stop"
Set-Location $PSScriptRoot
if (-not (Test-Path ".env")) {
    Copy-Item ".env.example" ".env"
    Write-Host "Created .env. Change POSTGRES_PASSWORD, then run again." -ForegroundColor Yellow
    exit 1
}
docker version | Out-Null
if ($LASTEXITCODE -ne 0) { throw "Docker Desktop is not running." }
function Confirm-DockerCommand([string]$Step) {
    if ($LASTEXITCODE -ne 0) { throw "$Step failed. Fix the Docker error shown above." }
}
switch ($Action) {
    "start" { docker compose up -d postgres; Confirm-DockerCommand "Starting PostgreSQL" }
    "stop" { docker compose down; Confirm-DockerCommand "Stopping warehouse" }
    "status" { docker compose --profile etl run --rm warehouse-status; Confirm-DockerCommand "Warehouse status" }
    "export-wide" {
        docker compose up -d postgres
        Confirm-DockerCommand "Starting PostgreSQL"
        docker compose --profile etl run --rm warehouse-status python -m warehouse.operations export banner_wide --output /exports/banner_wide.csv
        Confirm-DockerCommand "Exporting wide Banner warehouse data"
        docker compose --profile etl run --rm warehouse-status python -m warehouse.operations export cambodia_geography --output /exports/cambodia_geography.csv
        Confirm-DockerCommand "Exporting Cambodia geography dimension"
        docker compose --profile etl run --rm warehouse-status python -m warehouse.operations export geography_coverage --output /exports/geography_coverage.csv
        Confirm-DockerCommand "Exporting Cambodia geography coverage"
        Write-Host "Created banner_wide.csv, cambodia_geography.csv, and geography_coverage.csv" -ForegroundColor Green
    }
    "full" {
        docker compose up -d postgres
        Confirm-DockerCommand "Starting PostgreSQL"
        docker compose --profile etl build warehouse-etl
        Confirm-DockerCommand "Building warehouse ETL"
        docker compose --profile etl run --rm warehouse-etl python -m warehouse.etl.run --full
        Confirm-DockerCommand "Full warehouse load"
        docker compose --profile etl run --rm warehouse-status
        Confirm-DockerCommand "Warehouse status"
    }
    "incremental" {
        docker compose up -d postgres
        Confirm-DockerCommand "Starting PostgreSQL"
        docker compose --profile etl build warehouse-etl
        Confirm-DockerCommand "Building warehouse ETL"
        docker compose --profile etl run --rm warehouse-etl
        Confirm-DockerCommand "Incremental warehouse load"
        docker compose --profile etl run --rm warehouse-status
        Confirm-DockerCommand "Warehouse status"
    }
}
