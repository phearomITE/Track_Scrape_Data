param(
    [string]$ExportFile = "All Banner Tracking in Oct'26.xlsx",
    [string]$ExpectedThrough = (Get-Date).AddDays(-1).ToString('yyyy-MM-dd')
)

$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot

docker compose up -d postgres
if ($LASTEXITCODE -ne 0) { throw 'PostgreSQL startup failed.' }

docker compose --profile etl run --build --rm warehouse-etl python -m warehouse.source_check --through $ExpectedThrough
if ($LASTEXITCODE -ne 0) { throw 'The mounted SQLite source is older than the requested date. Scrape/export first; check the notebook database path.' }

# Explicit command also works with the earlier entrypoint version.
docker compose --profile etl run --build --rm warehouse-etl python -m warehouse.etl.run --full
if ($LASTEXITCODE -ne 0) { throw 'Warehouse ETL failed. Read the error above before refreshing BI.' }

docker compose --profile etl run --build --rm warehouse-status
if ($LASTEXITCODE -ne 0) { throw 'Warehouse status failed.' }

docker compose --profile etl run --rm warehouse-status python -m warehouse.operations verify-excel --file "/excel/$ExportFile"
if ($LASTEXITCODE -ne 0) { throw 'Excel/warehouse comparison failed. Read the message differences above.' }

Write-Host 'Warehouse and Excel match. Refresh Power BI Desktop with Home -> Refresh.'
