$ErrorActionPreference = 'Stop'
$project = Split-Path -Parent $PSScriptRoot
Set-Location $project
$python = & py -3.11 -c "import sys; print(sys.executable)"
if ($LASTEXITCODE -ne 0) { throw 'Python 3.11 is required.' }
New-Item -ItemType Directory -Force -Path (Join-Path $project 'logs') | Out-Null
$mutex = New-Object System.Threading.Mutex($false, 'Global\BannerFourReportsDaily')
if (-not $mutex.WaitOne(0)) { throw 'Daily scraping is already running.' }
$result = 1
try {
    $log = Join-Path $project ('logs\scrape_' + (Get-Date -Format yyyyMMdd_HHmmss) + '.log')
    & $python -u scripts/daily_scrape.py *> $log
    $result = $LASTEXITCODE
} finally {
    $mutex.ReleaseMutex()
    $mutex.Dispose()
}
exit $result
