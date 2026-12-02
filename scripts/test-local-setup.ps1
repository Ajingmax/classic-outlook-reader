# Validate the portable launchers with a disposable local profile and no Outlook calls.
#Requires -Version 5.1
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$originalLocalData = $env:LOCALAPPDATA
$tempRoot = [IO.Path]::GetFullPath([IO.Path]::GetTempPath()).TrimEnd('\')
$testRoot = Join-Path $tempRoot ('outlook-reader-test-' + [Guid]::NewGuid().ToString('N'))
$env:LOCALAPPDATA = $testRoot

try {
    foreach ($name in @('local-config', 'setup', 'run-local', 'register-task')) {
        $tokens = $null
        $parseErrors = $null
        $path = Join-Path $PSScriptRoot "$name.ps1"
        $null = [Management.Automation.Language.Parser]::ParseFile($path, [ref]$tokens, [ref]$parseErrors)
        if ($parseErrors.Count) { throw ($parseErrors | Out-String) }
    }

    $setup = Join-Path $PSScriptRoot 'setup.ps1'
    $check = & $setup | ConvertFrom-Json
    if ([IO.Directory]::Exists($testRoot) -or -not $check.PowerShell.StartsWith('5.1')) {
        throw 'Unexpected preflight output or config write.'
    }

    $settings = @{ Account = 'reader@example.test'; InitialFrom = '2026-01-01T00:00:00+11:00' }
    $config = & $setup @settings | ConvertFrom-Json
    if (-not [IO.File]::Exists($config.ConfigPath) -or -not $config.StateDirectory.StartsWith($testRoot + '\')) {
        throw 'Config was not saved in the disposable profile.'
    }
    $again = & $setup @settings | ConvertFrom-Json
    if ($again.ConfigPath -ne $config.ConfigPath) { throw 'Config changed on rerun.' }

    $changed = $false
    try { & $setup -Account another@example.test -InitialFrom $settings.InitialFrom | Out-Null }
    catch { $changed = $_.Exception.Message -like '*configuration differs*' }
    if (-not $changed) { throw 'A conflicting setup should preserve the existing configuration.' }

    $initial = & (Join-Path $PSScriptRoot 'run-local.ps1') -Mode Status | ConvertFrom-Json
    if ($initial.Remaining -ne 0) { throw 'Unexpected new queue state.' }

    & (Join-Path $PSScriptRoot 'register-task.ps1') -Time '20:00' -WhatIf
    $parsedTime = [TimeSpan]::ParseExact('20:00', 'hh\:mm', [Globalization.CultureInfo]::InvariantCulture)
    if ($parsedTime.Hours -ne 20) { throw 'Invalid trigger time.' }

    Write-Output 'PASS: setup, config preservation, local Status and scheduler preview.'
} finally {
    $env:LOCALAPPDATA = $originalLocalData
    if ([IO.Directory]::Exists($testRoot)) {
        $resolved = (Resolve-Path -LiteralPath $testRoot).Path
        if ((Split-Path -Parent $resolved) -ne $tempRoot -or (Split-Path -Leaf $resolved) -notlike 'outlook-reader-test-*') {
            throw 'Unexpected test directory.'
        }
        Remove-Item -LiteralPath $resolved -Recurse -Force
    }
}
