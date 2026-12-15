param([string]$OutputDirectory = ".\backups")
$ErrorActionPreference = "Stop"
$project = Split-Path -Parent $PSScriptRoot
Set-Location $project
. "$PSScriptRoot\docker_postgres.ps1"
Start-WarehousePostgres
$stamp = Get-Date -Format "yyyyMMdd_HHmmss"
New-Item -ItemType Directory -Force -Path $OutputDirectory | Out-Null
$containerFile = "/tmp/Data_Warehouse_$stamp.backup"
$localFile = Join-Path $OutputDirectory "Data_Warehouse_$stamp.backup"
docker exec data-warehouse-postgres pg_dump -U postgres -d Data_Warehouse -Fc -f $containerFile
Confirm-NativeSuccess "Creating the PostgreSQL backup"
docker cp "data-warehouse-postgres:$containerFile" $localFile
Confirm-NativeSuccess "Copying the PostgreSQL backup"
docker exec data-warehouse-postgres rm $containerFile
Confirm-NativeSuccess "Removing the temporary container backup"
Copy-Item ".\data\banner_tracking.db" (Join-Path $OutputDirectory "banner_tracking_$stamp.db")
Write-Host "Backup complete: $localFile" -ForegroundColor Green
