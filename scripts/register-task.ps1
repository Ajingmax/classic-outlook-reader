# Register an opt-in daily scanner under the current signed-in Windows account.
#Requires -Version 5.1
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][ValidatePattern('^([01]\d|2[0-3]):[0-5]\d$')][string]$Time,
    [ValidatePattern('^[a-zA-Z0-9][a-zA-Z0-9 ._-]{0,79}$')][string]$TaskName = 'Classic Outlook Reader Scan'
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'local-config.ps1')
$null = Get-ReaderConfig
$runScript = Join-Path $PSScriptRoot 'run-local.ps1'
$readerScript = Join-Path $PSScriptRoot 'incremental-outlook.ps1'
if (-not [IO.File]::Exists($readerScript)) {
    throw "Missing incremental reader at '$readerScript'."
}
if (-not $PSCmdlet.ShouldProcess($TaskName, "Register daily scan at $Time Windows local time")) { return }

$identity = [Security.Principal.WindowsIdentity]::GetCurrent().Name
$engine = Join-Path $PSHOME 'powershell.exe'
$arguments = '-NoLogo -NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy RemoteSigned -File "' + $runScript + '" -Mode Scan'
$at = [DateTime]::Today.Add([TimeSpan]::ParseExact($Time, 'hh\:mm', [Globalization.CultureInfo]::InvariantCulture))
$action = New-ScheduledTaskAction -Execute $engine -Argument $arguments -WorkingDirectory $PSScriptRoot
$trigger = New-ScheduledTaskTrigger -Daily -At $at
$principal = New-ScheduledTaskPrincipal -UserId $identity -LogonType Interactive -RunLevel Limited
$settings = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Principal $principal -Settings $settings `
    -Description 'Prepare one local Classic Outlook Reader batch for review.' -Confirm:$false | Out-Null

[pscustomobject]@{
    TaskName = $TaskName
    LocalTime = $Time
    TimeZone = [TimeZoneInfo]::Local.Id
    WindowsUser = $identity
    Action = 'Scan'
} | ConvertTo-Json
