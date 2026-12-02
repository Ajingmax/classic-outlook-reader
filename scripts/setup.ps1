# Requires a configured local Windows user profile. The optional COM check reads account names only.
#Requires -Version 5.1
[CmdletBinding(DefaultParameterSetName = 'Check')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Configure')]
    [ValidatePattern('^[^\s@]+@[^\s@]+$')][string]$Account,
    [Parameter(Mandatory, ParameterSetName = 'Configure')]
    [ValidatePattern('^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2}(\.\d{1,7})?)?(Z|[+-]\d{2}:\d{2})$')]
    [string]$InitialFrom,
    [Parameter(ParameterSetName = 'Configure')][string]$StateDirectory,
    [Parameter(ParameterSetName = 'Configure')][string]$ReportDirectory,
    [switch]$CheckOutlook
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'local-config.ps1')
$readerHome = Get-ReaderHome

if ($CheckOutlook) {
    $outlook = New-Object -ComObject Outlook.Application
    $session = $outlook.GetNamespace('MAPI')
    $accounts = @(
        foreach ($profileAccount in $session.Accounts) {
            $address = [string]$profileAccount.SmtpAddress
            if ($address) { $address }
        }
    )
    if ($Account -and $accounts -notcontains $Account) {
        throw 'The configured SMTP account was not found in the Classic Outlook profile.'
    }
    if ($PSCmdlet.ParameterSetName -eq 'Check') {
        [pscustomobject]@{ Accounts = $accounts; OutlookOffline = [bool]$session.Offline } | ConvertTo-Json
        return
    }
}
if ($PSCmdlet.ParameterSetName -eq 'Check') {
    [pscustomobject]@{ PowerShell = $PSVersionTable.PSVersion.ToString(); RuntimeDirectory = $readerHome } |
        ConvertTo-Json
    return
}

$parsed = [DateTimeOffset]::MinValue
if (-not [DateTimeOffset]::TryParse($InitialFrom, [Globalization.CultureInfo]::InvariantCulture,
        [Globalization.DateTimeStyles]::None, [ref]$parsed)) {
    throw 'InitialFrom must be a valid ISO 8601 timestamp with Z or an explicit UTC offset.'
}

if ($parsed -gt [DateTimeOffset]::UtcNow) { throw 'InitialFrom is in the future.' }

function Resolve-ReaderDirectory([string]$Value, [string]$DefaultName) {
    if ([string]::IsNullOrWhiteSpace($Value)) { return (Join-Path $readerHome $DefaultName) }
    $provider = $null
    $drive = $null
    $path = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Value, [ref]$provider, [ref]$drive)
    if ($provider.Name -ne 'FileSystem') { throw "Use a file system directory for $DefaultName." }
    return [IO.Path]::GetFullPath($path)
}

$config = [ordered]@{
    Account = $Account
    InitialFrom = $InitialFrom
    StateDirectory = Resolve-ReaderDirectory $StateDirectory 'state'
    ReportDirectory = Resolve-ReaderDirectory $ReportDirectory 'reports'
}
if ($config.StateDirectory.TrimEnd('\') -eq $config.ReportDirectory.TrimEnd('\')) {
    throw 'Choose separate state and report directories.'
}
$configPath = Join-Path $readerHome 'config.json'
$configJson = $config | ConvertTo-Json
if ([IO.File]::Exists($configPath)) {
    $existing = Get-ReaderConfig
    foreach ($key in $config.Keys) {
        if ($existing.$key -ne $config[$key]) {
            throw "An existing configuration differs at '$configPath'. Preserve its queue and reports before replacing the configuration."
        }
    }
} else {
    [void][IO.Directory]::CreateDirectory($readerHome)
    $temporary = Join-Path $readerHome ([Guid]::NewGuid().ToString() + '.tmp')
    try {
        [IO.File]::WriteAllText($temporary, $configJson, [Text.UTF8Encoding]::new($false))
        [IO.File]::Move($temporary, $configPath)
    } finally {
        [IO.File]::Delete($temporary)
    }
}

$config['ConfigPath'] = $configPath
$config | ConvertTo-Json
