$ErrorActionPreference = 'Stop'
$project = Split-Path -Parent $PSScriptRoot
if ((Get-TimeZone).Id -ne 'SE Asia Standard Time') { throw 'Set Windows timezone to Cambodia (SE Asia Standard Time) before installing.' }
$runner = Join-Path $PSScriptRoot 'daily_scrape.ps1'
$action = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$runner`"" -WorkingDirectory $project
$trigger = New-ScheduledTaskTrigger -Daily -At '07:40'
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -WakeToRun -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Hours 20) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
$principal = New-ScheduledTaskPrincipal -UserId ([System.Security.Principal.WindowsIdentity]::GetCurrent().Name) -LogonType Interactive -RunLevel Limited
Register-ScheduledTask -TaskName 'Tracking Four Reports Daily 0740' -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Description 'Scrape and export Banner, Calendar, Parasol, Wall Banner, Critical Location, Cooler Box 22L and Engagement Project through the previous day at 07:40 Cambodia time.' -Force
if (Get-ScheduledTask -TaskName 'Tracking Four Reports Daily 2300' -ErrorAction SilentlyContinue) {
    Unregister-ScheduledTask -TaskName 'Tracking Four Reports Daily 2300' -Confirm:$false
}

