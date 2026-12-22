param([string]$Time = "18:15")
$ErrorActionPreference = "Stop"
$project = Split-Path -Parent $PSScriptRoot
$script = Join-Path $project "scripts\daily_pipeline.ps1"
$action = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$script`"" -WorkingDirectory $project
$trigger = New-ScheduledTaskTrigger -Daily -At $Time
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Hours 2)
Register-ScheduledTask -TaskName "Banner Data Warehouse Daily" -Action $action -Trigger $trigger -Settings $settings -Description "Scrape Banner Telegram data, load PostgreSQL Banner warehouse, validate, and report status" -Force
Write-Host "Scheduled daily warehouse load at $Time." -ForegroundColor Green
