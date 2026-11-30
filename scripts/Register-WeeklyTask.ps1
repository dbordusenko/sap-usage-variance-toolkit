<#
.SYNOPSIS
  Registers (or removes) a Windows scheduled task that runs scripts\Run-Weekly.ps1 every week.
  The task runs as the current user, only while that user is logged on (Excel needs the desktop session).

.EXAMPLE
  .\scripts\Register-WeeklyTask.ps1                       # Monday 07:00
  .\scripts\Register-WeeklyTask.ps1 -Day Friday -At 06:30
  .\scripts\Register-WeeklyTask.ps1 -Remove
#>
[CmdletBinding()]
param([string]$Day = 'Monday', [string]$At = '07:00', [switch]$Remove, [string]$TaskName = 'Variance analysis - weekly run')
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if ($Remove) { Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false; Write-Host "Removed task '$TaskName'."; return }
$runArgs = '-NoProfile -ExecutionPolicy Bypass -File "' + (Join-Path $root 'scripts\Run-Weekly.ps1') + '"'
$action = New-ScheduledTaskAction -Execute (Join-Path $PSHOME 'powershell.exe') -Argument $runArgs -WorkingDirectory $root
$trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek $Day -At $At
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Hours 2) -MultipleInstances IgnoreNew
Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Principal $principal -Settings $settings -Description 'Report Pivot -> load into the data workbook (gated) -> history snapshot -> issues -> reports -> KPI. Log: logs\weekly_*.log' -Force | Out-Null
Write-Host "Registered '$TaskName': every $Day at $At, runs: powershell.exe $runArgs"
