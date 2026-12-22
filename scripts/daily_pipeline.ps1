param([switch]$SkipTelegramScrape)
$ErrorActionPreference = "Stop"
$project = Split-Path -Parent $PSScriptRoot
Set-Location $project
. "$PSScriptRoot\docker_postgres.ps1"
. "$PSScriptRoot\python_environment.ps1"
Initialize-PythonEnvironment
$python = $script:WarehousePython
$mutex = New-Object System.Threading.Mutex($false, "Global\BannerWarehouseDaily")
if (-not $mutex.WaitOne(0)) { throw "Another Banner warehouse daily pipeline is already running." }
New-Item -ItemType Directory -Force -Path ".\logs" | Out-Null
$log = ".\logs\daily_$(Get-Date -Format yyyyMMdd_HHmmss).log"
Start-Transcript -Path $log
try {
    if (-not $SkipTelegramScrape) {
        Write-Host "Step 1/3: Scraping Banner data from Telegram..."
        & $python main.py scrape_banner_daily
        if ($LASTEXITCODE -ne 0) {
            throw "Banner Telegram scrape failed with exit code $LASTEXITCODE. Warehouse ETL was not started."
        }
    }
    Write-Host "Step 2/3: Loading Banner data into PostgreSQL..."
    & ".\scripts\run_warehouse.ps1"
    if ($LASTEXITCODE -ne 0) { throw "Warehouse ETL failed with exit code $LASTEXITCODE." }
    Write-Host "Step 3/3: Checking Banner warehouse status..."
    & $python -m warehouse.operations status
    if ($LASTEXITCODE -ne 0) { throw "Warehouse status check failed with exit code $LASTEXITCODE." }
} finally {
    Stop-Transcript
    $mutex.ReleaseMutex()
    $mutex.Dispose()
}
