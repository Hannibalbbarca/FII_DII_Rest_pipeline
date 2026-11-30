param(
    [string]$At = "20:30",
    [string]$TaskName = "FII-DII-Retail-Daily"
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $PSScriptRoot
$Runner = Join-Path $RepoRoot "scripts\run_daily.ps1"

if (-not (Test-Path -LiteralPath $Runner)) {
    throw "Daily runner not found: $Runner"
}

$PowerShell = (Get-Command powershell.exe).Source
$Arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$Runner`""
$Action = New-ScheduledTaskAction -Execute $PowerShell -Argument $Arguments -WorkingDirectory $RepoRoot
$Trigger = New-ScheduledTaskTrigger -Daily -At $At
$Settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Hours 2)

Register-ScheduledTask -TaskName $TaskName -Action $Action -Trigger $Trigger -Settings $Settings -Description "Fetch daily FII/DII and exchange turnover, then rebuild gross and percentage Excel outputs." -Force | Out-Null
Write-Host "Installed scheduled task '$TaskName' at $At local time."
