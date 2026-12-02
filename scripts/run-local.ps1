# Run the configured reader. A scheduled Scan only prepares the pending batch.
#Requires -Version 5.1
[CmdletBinding()]
param(
    [ValidateSet('Scan', 'Status', 'List', 'Read', 'Ack', 'Defer', 'Commit')][string]$Mode = 'Scan',
    [string]$Batch,
    [int[]]$Index,
    [ValidateRange(0,2147483647)][int]$Offset,
    [ValidateRange(1,20000)][int]$Limit,
    [string]$Outcome,
    [string[]]$SummaryFiles
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'local-config.ps1')
$config = Get-ReaderConfig
$configArguments = @{
    Account = $config.Account
    InitialFrom = $config.InitialFrom
    StateDirectory = $config.StateDirectory
    ReportDirectory = $config.ReportDirectory
}
& (Join-Path $PSScriptRoot 'incremental-outlook.ps1') @configArguments @PSBoundParameters
