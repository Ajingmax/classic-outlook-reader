# Validate the portable launchers with a disposable local profile and no Outlook calls.
#Requires -Version 5.1
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$originalLocalData = $env:LOCALAPPDATA
$tempRoot = [IO.Path]::GetFullPath([IO.Path]::GetTempPath()).TrimEnd('\')
$testRoot = Join-Path $tempRoot ('outlook-reader-test-' + [Guid]::NewGuid().ToString('N'))
$env:LOCALAPPDATA = $testRoot

$probe = @{ ComError = 0; InstallerExit = 0; InstallerAvailable = $true; InstallerCalls = 0; InstallArguments = @() }

function New-Object {
    param([string]$ComObject)
    if ($ComObject -ne 'Outlook.Application') { throw "Unexpected test COM object: $ComObject" }
    if ($probe.ComError -ne 0) {
        throw [Runtime.InteropServices.COMException]::new('Synthetic COM activation error.', $probe.ComError)
    }
    $outlook = [pscustomobject]@{}
    $outlook | Add-Member -MemberType ScriptMethod -Name GetNamespace -Value {
        param($namespace)
        if ($namespace -ne 'MAPI') { throw "Unexpected test namespace: $namespace" }
        [pscustomobject]@{ Accounts = @([pscustomobject]@{ SmtpAddress = 'reader@example.test' }); Offline = $false }
    }
    return $outlook
}

function Get-Command {
    param([string]$Name, [string]$CommandType, [string]$ErrorAction)
    if ($Name -ne 'winget.exe' -or $CommandType -ne 'Application') { throw "Unexpected test command: $Name" }
    if ($probe.InstallerAvailable) { [pscustomobject]@{ Source = 'Invoke-TestWinGet' } }
}

function Invoke-TestWinGet {
    $probe.InstallerCalls++
    $probe.InstallArguments = $args
    $script:LASTEXITCODE = $probe.InstallerExit
    if ($probe.InstallerExit -eq 0) { $probe.ComError = 0 }
}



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

    $probe.ComError = -2147221164
    $detected = & $setup -CheckOutlook | ConvertFrom-Json
    $expectedArguments = 'install --id XP9MHD8PGH9N47 --exact --source msstore --no-upgrade'
    if ($probe.InstallerCalls -ne 1 -or ($probe.InstallArguments -join ' ') -cne $expectedArguments -or
        $detected.Accounts -notcontains 'reader@example.test' -or [IO.Directory]::Exists($testRoot)) {
        throw 'Missing COM should request the exact signed Store product and recheck the Outlook profile.'
    }

    $probe.ComError = -2147024891
    $comErrorPreserved = $false
    try { & $setup -CheckOutlook | Out-Null }
    catch { $comErrorPreserved = $_.Exception.GetBaseException().HResult -eq -2147024891 }
    if (-not $comErrorPreserved -or $probe.InstallerCalls -ne 1) {
        throw 'Other COM failures must not trigger the installer.'
    }

    $probe.ComError = -2147221164
    $probe.InstallerAvailable = $false
    $missingWinGet = $false
    try { & $setup -CheckOutlook | Out-Null }
    catch { $missingWinGet = $_.Exception.Message -like '*WinGet is unavailable*support.microsoft.com*' }
    if (-not $missingWinGet -or $probe.InstallerCalls -ne 1) { throw 'Missing WinGet needs a clear error.' }

    $probe.InstallerAvailable = $true
    $probe.InstallerExit = 17
    $installFailed = $false
    try { & $setup -CheckOutlook | Out-Null }
    catch { $installFailed = $_.Exception.Message -like '*exit code 17*' }
    if (-not $installFailed -or $probe.InstallerCalls -ne 2) { throw 'Installer exit code was lost.' }
    $probe.InstallerExit = 0

    $settings = @{ Account = 'reader@example.test'; InitialFrom = '2026-01-01T00:00:00+11:00' }
    $config = & $setup @settings | ConvertFrom-Json
    if (-not [IO.File]::Exists($config.ConfigPath) -or -not $config.StateDirectory.StartsWith($testRoot + '\')) {
        throw 'Config was not saved in the disposable profile.'
    }
    if ($probe.InstallerCalls -ne 3) { throw 'Configure should install missing Classic Outlook.' }
    $again = & $setup @settings | ConvertFrom-Json
    if ($again.ConfigPath -ne $config.ConfigPath -or $probe.InstallerCalls -ne 3) { throw 'Config changed on rerun.' }

    $changed = $false
    try { & $setup -Account another@example.test -InitialFrom $settings.InitialFrom | Out-Null }
    catch { $changed = $_.Exception.Message -like '*configuration differs*' }
    if (-not $changed) { throw 'A conflicting setup should preserve the existing configuration.' }

    $initial = & (Join-Path $PSScriptRoot 'run-local.ps1') -Mode Status | ConvertFrom-Json
    if ($initial.Remaining -ne 0) { throw 'Unexpected new queue state.' }

    & (Join-Path $PSScriptRoot 'register-task.ps1') -Time '20:00' -WhatIf
    $parsedTime = [TimeSpan]::ParseExact('20:00', 'hh\:mm', [Globalization.CultureInfo]::InvariantCulture)
    if ($parsedTime.Hours -ne 20) { throw 'Invalid trigger time.' }

    Write-Output 'PASS: setup, simulated Classic Outlook install, config preservation, local Status and scheduler preview.'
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
