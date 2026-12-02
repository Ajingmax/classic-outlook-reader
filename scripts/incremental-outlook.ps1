# Read-only Outlook review in durable, resumable batches.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$Account,
    [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$InitialFrom,
    [ValidateSet('Scan','List','Read','Ack','Defer','Commit','Status')][string]$Mode = 'Scan',
    [string]$Batch,
    [int[]]$Index,
    [ValidateRange(0,2147483647)][int]$Offset = 0,
    [ValidateRange(1,20000)][int]$Limit,
    [string]$Outcome,
    [string[]]$SummaryFiles,
    [string]$StateDirectory,
    [string]$ReportDirectory
)
$ErrorActionPreference = 'Stop'
$Account = $Account.Trim().ToLowerInvariant()
if (-not $Account) { throw 'Specify the SMTP address of a configured Outlook account.' }
function Convert-ScanDate([string]$Value, [string]$Name) {
    $parsed = [DateTimeOffset]::MinValue
    if ($Value -notmatch '^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2}(\.\d{1,7})?)?(Z|[+-]\d{2}:\d{2})$' -or
        -not [DateTimeOffset]::TryParse($Value, [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]::None, [ref]$parsed)) {
        throw "$Name must be an ISO 8601 timestamp with Z or an explicit UTC offset."
    }
    return $parsed
}
$start = (Convert-ScanDate $InitialFrom 'InitialFrom').ToUnixTimeSeconds()
$now = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
if ($start -gt $now) { throw 'InitialFrom is in the future.' }
$overlap = 3 * 86400
$utf8 = [Text.UTF8Encoding]::new($false)

function Get-Hash([string]$value) {
    $hash = [Security.Cryptography.SHA256]::Create()
    try { return [BitConverter]::ToString($hash.ComputeHash([Text.Encoding]::UTF8.GetBytes($value))).Replace('-','').ToLowerInvariant() }
    finally { $hash.Dispose() }
}

function Resolve-LocalPath([string]$value) {
    return [IO.Path]::GetFullPath($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($value))
}
if (-not $StateDirectory) {
    $profileRoot = Join-Path (Join-Path $env:LOCALAPPDATA 'ClassicOutlookReader') (Get-Hash $Account)
    $StateDirectory = Join-Path $profileRoot 'state'
}
$StateDirectory = Resolve-LocalPath $StateDirectory
if (-not $ReportDirectory) { $ReportDirectory = Join-Path (Split-Path -Parent $StateDirectory) 'reports' }
$ReportDirectory = Resolve-LocalPath $ReportDirectory
$statePath = Join-Path $StateDirectory 'cursor.json'
$ledgerPath = Join-Path $StateDirectory 'decisions.jsonl'

function Save-Text([string]$path, [string]$content) {
    $temp = Join-Path $StateDirectory ([guid]::NewGuid().ToString('N') + '.tmp')
    try {
        [IO.File]::WriteAllText($temp, $content, $utf8)
        if ([IO.File]::Exists($path)) { [IO.File]::Replace($temp, $path, ($path + '.previous')) }
        else { [IO.File]::Move($temp, $path) }
    } finally {
        if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) }
    }
}
function Write-Result($value) { ConvertTo-Json -InputObject $value -Depth 8 -Compress }
function Save-State { Save-Text $statePath (Write-Result $state) }
function Get-Decisions {
    $result = @{}
    $lineNumber = 0
    foreach ($line in $ledgerLines) {
        $lineNumber++
        if ([string]::IsNullOrWhiteSpace($line)) { continue }
        try {
            $decision = ConvertFrom-Json -InputObject $line
            if ($decision.Key -cnotmatch '^[0-9a-f]{64}$' -or $decision.Batch -cnotmatch '^[0-9a-f]{32}$' -or
                $decision.Action -cnotin @('Ack','Defer') -or [string]::IsNullOrWhiteSpace($decision.Outcome)) {
                throw 'Missing or invalid key, batch, action, or outcome.'
            }
            $result[$decision.Key] = $decision
        } catch { throw "Invalid decision ledger at line ${lineNumber}: $($_.Exception.Message)" }
    }
    return ,$result
}
function Test-Acknowledged([string]$key) {
    return $decisions.ContainsKey($key) -and $decisions[$key].Action -eq 'Ack'
}
function Test-Reviewed([string]$key) {
    return (Test-Acknowledged $key) -or ($decisions.ContainsKey($key) -and $decisions[$key].Batch -eq $state.Pending.Id)
}
function Get-Status {
    $pending = $state.Pending
    $remaining = 0
    $count = 0
    if ($pending) {
        $count = @($pending.Rows).Count
        foreach ($row in $pending.Rows) { if (-not (Test-Reviewed $row.Key)) { $remaining++ } }
    }
    [ordered]@{
        Batch=$pending.Id; FromUtc=$pending.From; UntilUtc=$pending.Until; Count=$count
        Remaining=$remaining; Deferred=@($state.Deferred).Count; CursorUtc=$state.Cursor
        Processed=@($decisions.Values | Where-Object { $_.Action -eq 'Ack' }).Count
    }
}
function Get-Row([int]$n) {
    if ($n -lt 0 -or $n -ge @($state.Pending.Rows).Count) { throw "Invalid batch index $n." }
    return $state.Pending.Rows[$n]
}
function Get-MailStore {
    for ($attempt = 0; $attempt -lt 5; $attempt++) {
        try { $app = New-Object -ComObject Outlook.Application; break }
        catch [System.Runtime.InteropServices.COMException] {
            if ($_.Exception.HResult -ne -2147418111 -or $attempt -eq 4) { throw }
            Start-Sleep -Milliseconds 1200
        }
    }
    $script:session = $app.GetNamespace('MAPI')
    if ($session.Offline) { throw 'Outlook is offline. Reconnect and retry.' }
    foreach ($profileAccount in $session.Accounts) {
        if ([string]$profileAccount.SmtpAddress -eq $Account) {
            $deliveryStore = $profileAccount.DeliveryStore
            if (-not $deliveryStore) { throw 'The selected account has no delivery store.' }
            return ,$deliveryStore
        }
    }
    throw 'Classic Outlook does not have the configured SMTP account.'
}

function Test-MailItem($mail) {
    return $mail.MessageClass -like 'IPM.Note*' -or $mail.MessageClass -like 'IPM.Schedule.Meeting*'
}

function Get-Key($mail) {
    $accessor = $mail.PropertyAccessor
    try { $messageId = [string]$accessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x1035001F') }
    catch [System.Runtime.InteropServices.COMException] {
        if ($_.Exception.GetBaseException().HResult -ne -2147221233) { throw }
        $messageId = ''
    }
    if (-not $messageId) { $messageId = 'entry:' + [string]$mail.Parent.StoreID + ':' + [string]$mail.EntryID }
    return Get-Hash $messageId
}

function Test-Restricted($mail) {
    # Meeting items do not always implement the MailItem permission property.
    $permission = $mail.Permission
    return $mail.MessageClass -like '*.RPMSG*' -or $permission -gt 0 -or $mail.Sensitivity -ge 2
}


function Get-DatedRows($folder, [bool]$inSent, [string]$field) {
    $items = $folder.Items
    $items.Sort("[$field]", $true)
    for ($itemIndex = 1; $itemIndex -le $items.Count; $itemIndex++) {
        $mail = $items.Item($itemIndex)
        if (-not (Test-MailItem $mail)) { continue }
        $stamp = $mail.$field
        if (-not $stamp) { continue }
        $at = ([DateTimeOffset]([datetime]$stamp)).ToUnixTimeSeconds()
        if ($at -lt $from) { break }
        if ($at -gt $until) { continue }
        $messageKey = Get-Key $mail
        if ($known.Add($messageKey)) {
            $rows.Add([pscustomobject]@{
                Key=$messageKey; EntryId=[string]$mail.EntryID; StoreId=[string]$folder.StoreID
                AtUtc=$at; InSent=$inSent; TimeField=$field
            })
        } elseif ($deferredByKey.ContainsKey($messageKey)) {
            $deferredByKey[$messageKey].EntryId = [string]$mail.EntryID
        }
    }
}
function Get-FolderRows($folder, [bool]$inSent) {
    if ($excluded.Contains([string]$folder.EntryID)) { return }
    if ($folder.PropertyAccessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/0x36010003') -eq 2) { return }
    $inSent = $inSent -or ([string]$folder.EntryID -eq $sentId)
    if ($folder.DefaultItemType -eq 0) {
        if ($inSent) { Get-DatedRows $folder $true 'SentOn' }
        else {
            Get-DatedRows $folder $false 'ReceivedTime'
            # A manually filed sent item may not have a meaningful ReceivedTime.
            if ([string]$folder.EntryID -ne $inboxId) { Get-DatedRows $folder $false 'SentOn' }
        }
    }
    foreach ($child in $folder.Folders) { Get-FolderRows $child $inSent }
}


function Get-BatchMail($row) {
    if ([string]$store.StoreID -ne $row.StoreId) { throw 'Batch store differs from the selected account.' }
    $mail = $session.GetItemFromID($row.EntryId, $row.StoreId)
    if (-not (Test-MailItem $mail) -or [string]$mail.Parent.StoreID -ne $row.StoreId -or (Get-Key $mail) -ne $row.Key) {
        throw 'The Outlook item does not match the batch identity.'
    }
    return ,$mail
}
function Get-Metadata($row, $mail, [int]$position) {
    [ordered]@{
        Index=$position; Key=$row.Key; AtUtc=$row.AtUtc; InSent=$row.InSent; TimeField=$row.TimeField
        Thread=[string]$mail.ConversationID; Subject=[string]$mail.Subject; Sender=[string]$mail.SenderName
        To=[string]$mail.To; Cc=[string]$mail.CC; Restricted=(Test-Restricted $mail)
    }
}

[void][IO.Directory]::CreateDirectory($StateDirectory)
$lock = [IO.File]::Open((Join-Path $StateDirectory 'reader.lock'), 'OpenOrCreate', 'ReadWrite', 'None')
try {
    if ([IO.File]::Exists($statePath)) {
        $state = ConvertFrom-Json -InputObject ([IO.File]::ReadAllText($statePath, $utf8))
        if ($state.Version -ne 1 -or $state.Account -ne $Account -or $state.InitialFrom -ne $start -or
            $null -eq $state.Cursor) {
            throw 'Invalid checkpoint or different account/start settings. Use the original settings or a new state directory.'
        }
    } else {
        if ([IO.File]::Exists($ledgerPath)) { throw 'Decision ledger exists without a checkpoint. Restore the checkpoint before proceeding.' }
        $state = [pscustomobject]@{Version=1; Account=$Account; InitialFrom=$start; Cursor=$start; Deferred=@(); Pending=$null}
    }
    $ledgerLines = @()
    if ([IO.File]::Exists($ledgerPath)) { $ledgerLines = [IO.File]::ReadAllLines($ledgerPath, $utf8) }
    $decisions = Get-Decisions

    if ($Mode -eq 'Status' -or ($Mode -eq 'Scan' -and $state.Pending)) { Write-Result (Get-Status); return }
    if ($Mode -ne 'Scan' -and (-not $Batch -or $Batch -ne $state.Pending.Id)) { throw 'Missing or stale batch ID. Run Scan or Status.' }
    if ($SummaryFiles.Count) {
        if ($Mode -ne 'Ack') { throw 'SummaryFiles is only supported with Ack.' }
        $reportRoot = $ReportDirectory.TrimEnd([char[]]'\/') + [IO.Path]::DirectorySeparatorChar
        $SummaryFiles = @(foreach ($file in $SummaryFiles) {
            $resolved = Resolve-LocalPath $file
            if (-not $resolved.StartsWith($reportRoot, [StringComparison]::OrdinalIgnoreCase) -or
                -not [IO.File]::Exists($resolved) -or [IO.Path]::GetExtension($resolved) -ne '.md') {
                throw 'SummaryFiles must be existing Markdown files inside ReportDirectory.'
            }
            $resolved
        })
    }

    if ($Mode -in @('Ack','Defer')) {
        if (-not $Index.Count) { throw 'Index is required.' }
        if ([string]::IsNullOrWhiteSpace($Outcome)) { throw 'Outcome is required for Ack and Defer.' }
        $newLines = @(foreach ($position in ($Index | Select-Object -Unique)) {
            $row = Get-Row $position
            Write-Result ([ordered]@{
                Action=$Mode; Batch=$state.Pending.Id; Key=$row.Key; AtUtc=$row.AtUtc
                Outcome=$Outcome.Trim(); SummaryFiles=@($SummaryFiles)
                ReviewedUtc=[DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
            })
        })
        $ledgerLines = @($ledgerLines) + $newLines
        Save-Text $ledgerPath (($ledgerLines -join [Environment]::NewLine) + [Environment]::NewLine)
        $decisions = Get-Decisions
        Write-Result (Get-Status)
        return
    }
    if ($Mode -eq 'Commit') {
        if ((Get-Status).Remaining -ne 0) { throw 'Batch has unreviewed items.' }
        $state.Deferred = @(foreach ($row in $state.Pending.Rows) {
            if ($decisions[$row.Key].Action -eq 'Defer') { $row }
        })
        $state.Cursor = $state.Pending.Until
        $state.Pending = $null
        Save-State
        Write-Result (Get-Status)
        return
    }

    if ($Mode -eq 'Read') {
        if ($Index.Count -ne 1) { throw 'Read requires exactly one index.' }
        $row = Get-Row $Index[0]
        if (Test-Acknowledged $row.Key) { throw 'Already acknowledged. No body was read.' }
    }
    $store = Get-MailStore
    if ($Mode -eq 'Scan') {
        $from = [Math]::Max($start, [long]$state.Cursor - $overlap)
        $until = $now
        if ($until -lt $state.Cursor) { throw 'System clock is earlier than the saved cursor.' }
        $known = [Collections.Generic.HashSet[string]]::new()
        $rows = [Collections.Generic.List[object]]::new()
        $deferredByKey = @{}
        foreach ($key in $decisions.Keys) { if (Test-Acknowledged $key) { [void]$known.Add($key) } }
        foreach ($row in $state.Deferred) {
            if ($known.Add($row.Key)) {
                $rows.Add($row)
                $deferredByKey[$row.Key] = $row
            }
        }
        $excluded = [Collections.Generic.HashSet[string]]::new()
        # Deleted, Outbox, Calendar, Contacts, Journal, Notes, Tasks, Drafts,
        # Junk, Conflicts, Sync Issues, Local Failures, Server Failures, RSS.
        foreach ($id in @(3,4,9,10,11,12,13,16,23,19,20,21,22,25)) {
            try { $systemFolder = $store.GetDefaultFolder($id) }
            catch [System.Runtime.InteropServices.COMException] {
                if ($_.Exception.GetBaseException().HResult -in @(-2147221233,-2147024809)) { continue }
                throw
            }
            if ($systemFolder) { [void]$excluded.Add([string]$systemFolder.EntryID) }
        }
        $sentId = [string]$store.GetDefaultFolder(5).EntryID
        $inboxId = [string]$store.GetDefaultFolder(6).EntryID
        foreach ($folder in $store.GetRootFolder().Folders) { Get-FolderRows $folder $false }
        $state.Pending = [pscustomobject]@{Id=[guid]::NewGuid().ToString('N'); From=$from; Until=$until; Rows=@($rows.ToArray() | Sort-Object AtUtc, Key)}
        Save-State
        Write-Result (Get-Status)
        return
    }
    if ($Mode -eq 'List') {
        if (-not $Limit) { $Limit = 10 }
        $next = $Offset
        $page = [Collections.Generic.List[object]]::new()
        while ($next -lt @($state.Pending.Rows).Count -and $page.Count -lt $Limit) {
            $position = $next
            $next++
            $row = Get-Row $position
            if (Test-Reviewed $row.Key) { continue }
            try { $mail = Get-BatchMail $row }
            catch [System.Runtime.InteropServices.COMException] {
                if ($_.Exception.GetBaseException().HResult -ne -2147221233) { throw }
                $page.Add([ordered]@{Index=$position; Key=$row.Key; Unavailable=$true; Reason='Outlook item moved or deleted. Defer if not reviewable.'})
                continue
            }
            $metadata = Get-Metadata $row $mail $position
            # Keep the preview bounded. The Read command pages the body separately.
            $metadata.Preview = ''
            if (-not $metadata.Restricted) {
                $text = [string]$mail.Body
                $previewLength = [Math]::Min(500, $text.Length)
                if ($previewLength -lt $text.Length -and [char]::IsHighSurrogate($text[$previewLength - 1])) { $previewLength-- }
                $metadata.Preview = $text.Substring(0, $previewLength)
            }
            $page.Add($metadata)
        }
        Write-Result ([ordered]@{Count=$page.Count; NextOffset=$next; End=($next -ge @($state.Pending.Rows).Count); Rows=$page.ToArray()})
        return
    }
    $mail = Get-BatchMail $row
    if (Test-Restricted $mail) { throw 'Outlook marks this message protected or private. Body is unavailable.' }
    $body = [string]$mail.Body
    if (-not $Limit) { $Limit = 6000 }
    if ($Offset -gt $body.Length) { throw 'Offset exceeds the body length.' }
    $length = [Math]::Min($Limit, $body.Length - $Offset)
    # Keep character offsets stable and avoid splitting a UTF-16 surrogate pair.
    if ($Offset -gt 0 -and $Offset -lt $body.Length -and
        [char]::IsHighSurrogate($body[$Offset - 1]) -and [char]::IsLowSurrogate($body[$Offset])) {
        throw 'Offset splits a Unicode character. Use the previous page NextOffset.'
    }
    if ($length -gt 0 -and $Offset + $length -lt $body.Length -and
        [char]::IsHighSurrogate($body[$Offset + $length - 1]) -and [char]::IsLowSurrogate($body[$Offset + $length])) {
        if ($length -eq 1) { throw 'Limit is too small for the next Unicode character. Use a limit of at least 2.' }
        $length--
    }
    $next = $Offset + $length
    $result = Get-Metadata $row $mail $Index[0]
    $result.Body = $body.Substring($Offset, $length)
    $result.NextOffset = $next
    $result.End = $next -eq $body.Length
    Write-Result $result
} finally { $lock.Dispose() }
