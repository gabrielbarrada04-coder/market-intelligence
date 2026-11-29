<#
.SYNOPSIS
  Registers a daily Windows Task Scheduler job (runs EVERY day, including weekends!).
  Default: 07:30 AM BRT (Morning Pre-Market Brief).
  To switch to End-of-Day: .\setup_daily_schedule.ps1 -RunTime "18:30"
#>
param(
    [string]$RunTime = "07:30"
)

$taskName = "DailyMarketMacroIntelligence"
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$scriptPath = Join-Path $scriptDir "market_brief.py"
$pythonExe = (Get-Command python).Source

$action = New-ScheduledTaskAction -Execute $pythonExe -Argument "`"$scriptPath`"" -WorkingDirectory $scriptDir
$trigger = New-ScheduledTaskTrigger -Daily -At $RunTime
# StartWhenAvailable ensures if laptop was off/asleep at 07:30, it runs as soon as you turn it on!
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable

Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Settings $settings -Description "Runs Daily Market & Macro Intelligence every day (including weekends)." -Force | Out-Null

Write-Host ""
Write-Host "[OK] Scheduled task '$taskName' created!" -ForegroundColor Green
Write-Host "     Frequency : EVERY DAY (Monday to Sunday, including weekends)"
Write-Host "     Run Time  : $RunTime (with automatic catch-up if PC was asleep)"
Write-Host "     Script    : $scriptPath"
Write-Host ""
Write-Host "To remove later: Unregister-ScheduledTask -TaskName '$taskName' -Confirm:`$false"
