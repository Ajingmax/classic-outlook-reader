# Configure the local profile and install Classic Outlook if its COM class is missing.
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

function Get-ClassicOutlookProfile {
    try {
        $outlook = New-Object -ComObject Outlook.Application
    } catch {
        # REGDB_E_CLASSNOTREG means the requested COM class is missing.
        if ($_.Exception.GetBaseException().HResult -ne -2147221164) { throw }
        $supportPage = 'https://support.microsoft.com/en-us/outlook/install-or-reinstall-classic-outlook-on-a-windows-pc'
        $winGet = Get-Command winget.exe -CommandType Application -ErrorAction SilentlyContinue
        if (-not $winGet) {
            throw "Classic Outlook COM is missing and WinGet is unavailable. See Microsoft's standalone installation instructions: $supportPage"
        }
        Write-Host 'Classic Outlook COM is missing. Installing Outlook for Windows (classic) from Microsoft Store.'
        & $winGet.Source install --id XP9MHD8PGH9N47 --exact --source msstore --no-upgrade | Out-Host
        if ($LASTEXITCODE -ne 0) {
            throw "Classic Outlook installation returned WinGet exit code $LASTEXITCODE. Complete pending installer prompts or use Microsoft's standalone installer: $supportPage"
        }
        try {
            $outlook = New-Object -ComObject Outlook.Application
        } catch {
            throw "Classic Outlook setup ran, but Outlook COM is unavailable: $($_.Exception.Message) Open Classic Outlook to finish setup, then rerun this script."
        }
    }
    $session = $outlook.GetNamespace('MAPI')
    $accounts = @(
        foreach ($profileAccount in $session.Accounts) {
            $address = [string]$profileAccount.SmtpAddress
            if ($address) { $address }
        }
    )
    [pscustomobject]@{ Accounts = $accounts; OutlookOffline = [bool]$session.Offline }
}

if ($PSCmdlet.ParameterSetName -eq 'Check') {
    if ($CheckOutlook) {
        Get-ClassicOutlookProfile | ConvertTo-Json
    } else {
        [pscustomobject]@{ PowerShell = $PSVersionTable.PSVersion.ToString(); RuntimeDirectory = $readerHome } |
            ConvertTo-Json
    }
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
}

$profile = Get-ClassicOutlookProfile
if ($profile.Accounts -notcontains $Account) {
    throw 'The configured SMTP account was not found. Open Classic Outlook and sign in to this account, then rerun setup.'
}
if (-not [IO.File]::Exists($configPath)) {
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
