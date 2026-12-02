# Shared runtime configuration for the local launchers.
function Get-ReaderHome {
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT -or $PSVersionTable.PSEdition -ne 'Desktop') {
        throw 'Run this script with Windows PowerShell 5.1 (powershell.exe).'
    }
    $localData = $env:LOCALAPPDATA
    if ([string]::IsNullOrWhiteSpace($localData)) {
        throw 'Run this script in the Windows user profile that has Classic Outlook configured.'
    }
    return [IO.Path]::Combine($localData, 'Classic Outlook Reader')
}

function Get-ReaderConfig {
    $path = Join-Path (Get-ReaderHome) 'config.json'
    if (-not [IO.File]::Exists($path)) {
        throw "Configuration missing at '$path'. Run scripts/setup.ps1 first."
    }
    $config = Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($name in @('Account', 'InitialFrom', 'StateDirectory', 'ReportDirectory')) {
        if ($config.$name -isnot [string] -or [string]::IsNullOrWhiteSpace($config.$name)) {
            throw "Configuration '$path' is missing a valid $name."
        }
    }
    return $config
}
