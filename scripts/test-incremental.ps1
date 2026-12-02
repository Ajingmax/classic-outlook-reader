# Run only with an offline stand-in for Outlook and an isolated temp directory.
. (Join-Path $PSScriptRoot 'test-reader.ps1')
$incremental = Join-Path $PSScriptRoot 'incremental-outlook.ps1'
$null = [System.Management.Automation.Language.Parser]::ParseFile($incremental, [ref]$tokens, [ref]$errors)
if ($errors.Count) { throw ($errors -join [Environment]::NewLine) }
$testRoot = Join-Path ([IO.Path]::GetTempPath()) ('classic-outlook-reader-test-' + [guid]::NewGuid().ToString('N'))
$reports = Join-Path $testRoot 'reports'
[void][IO.Directory]::CreateDirectory($reports)
$report = Join-Path $reports 'example.md'
$outsideReport = Join-Path $testRoot 'outside.md'
[IO.File]::WriteAllText($report, '# Reviewed')
[IO.File]::WriteAllText($outsideReport, '# Out of scope')
$settings = @{
    Account='mail@example.invalid'
    InitialFrom=$now.AddMinutes(-1).ToString('o')
    StateDirectory=(Join-Path $testRoot 'state')
    ReportDirectory=$reports
}
$statePath = Join-Path $settings.StateDirectory 'cursor.json'
$ledgerPath = Join-Path $settings.StateDirectory 'decisions.jsonl'
try {
    $initial = & $incremental @settings -Mode Status | ConvertFrom-Json
    if ($initial.Batch -or $initial.CursorUtc -ne $now.AddMinutes(-1).ToUnixTimeSeconds()) { throw 'Invalid initial status.' }
    $first = & $incremental @settings -Mode Scan | ConvertFrom-Json
    if (-not $first.Batch -or $first.Count -ne 1 -or $first.Remaining -ne 1) { throw 'Invalid scan.' }
    $batch = $first.Batch
    $resume = & $incremental @settings -Mode Scan | ConvertFrom-Json
    if ($resume.Batch -ne $batch) { throw 'Scan did not resume the first batch.' }
    $list = & $incremental @settings -Mode List -Batch $batch -Limit 1 | ConvertFrom-Json
    if ($list.Count -ne 1 -or $list.Rows[0].Index -ne 0 -or $list.Rows[0].Preview -cne $mail.Body) {
        throw 'List omitted the expected message.'
    }
    $bodyPage = & $incremental @settings -Mode Read -Batch $batch -Index 0 -Limit 2 | ConvertFrom-Json
    if ($bodyPage.Body -cne 'A' -or $bodyPage.NextOffset -ne 1 -or $bodyPage.End) { throw 'Incorrect Unicode page.' }
    Assert-Error { & $incremental @settings -Mode Commit -Batch $batch } 'unreviewed'
    Assert-Error { & $incremental @settings -Mode Ack -Batch $batch -Index 0,5 -Outcome 'Reviewed' } 'Invalid batch index'
    if ([IO.File]::Exists($ledgerPath)) { throw 'Invalid multi-index command partially mutated the ledger.' }
    Assert-Error { & $incremental @settings -Mode Ack -Batch $batch -Index 0 -Outcome ' ' } 'Outcome is required'
    Assert-Error { & $incremental @settings -Mode Ack -Batch $batch -Index 0 -Outcome 'Reviewed' -SummaryFiles $outsideReport } 'inside ReportDirectory'
    $mail.Permission = 1
    Assert-Error { & $incremental @settings -Mode Read -Batch $batch -Index 0 } 'protected or private'
    $mail.Permission = 0
    $deferred = & $incremental @settings -Mode Defer -Batch $batch -Index 0 -Outcome 'Review later' | ConvertFrom-Json
    if ($deferred.Remaining -ne 0 -or $deferred.Processed -ne 0) { throw 'Deferred count mismatch.' }
    $closed = & $incremental @settings -Mode Commit -Batch $batch | ConvertFrom-Json
    if ($closed.Batch -or $closed.Deferred -ne 1) { throw 'Deferred message was not retained.' }
    $second = & $incremental @settings -Mode Scan | ConvertFrom-Json
    if ($second.Batch -eq $batch -or $second.Count -ne 1 -or $second.Remaining -ne 1) { throw 'Deferred message did not reappear exactly once.' }
    Assert-Error { & $incremental @settings -Mode Commit -Batch $batch } 'stale batch'
    $checkpointBeforeAck = [IO.File]::ReadAllText($statePath)
    $done = & $incremental @settings -Mode Ack -Batch $second.Batch -Index 0 -Outcome 'Reviewed' -SummaryFiles $report | ConvertFrom-Json
    if ($done.Remaining -ne 0 -or $done.Processed -ne 1 -or [IO.File]::ReadAllText($statePath) -cne $checkpointBeforeAck) {
        throw 'Ack did not register through the independent durable ledger.'
    }
    $auditLines = [IO.File]::ReadAllLines($ledgerPath)
    if ($auditLines.Count -ne 2 -or ($auditLines[-1] | ConvertFrom-Json).SummaryFiles[0] -cne $report) {
        throw 'Decision history is missing a report link.'
    }
    $null = & $incremental @settings -Mode Commit -Batch $second.Batch
    $third = & $incremental @settings -Mode Scan | ConvertFrom-Json
    if ($third.Count -ne 0 -or $third.Processed -ne 1) { throw 'Acknowledged message was rescanned as new.' }
    'PASS: incremental scan/resume, list/read, protection, report validation, atomic review, deferred retry, cursor and ledger dedup. No real Outlook access.'
} finally {
    foreach ($path in @($report,$outsideReport,$statePath,$ledgerPath,($statePath + '.previous'),($ledgerPath + '.previous'),(Join-Path $settings.StateDirectory 'reader.lock'))) {
        if ([IO.File]::Exists($path)) { [IO.File]::Delete($path) }
    }
    if ([IO.Directory]::Exists($settings.StateDirectory)) { [IO.Directory]::Delete($settings.StateDirectory) }
    [IO.Directory]::Delete($reports)
    [IO.Directory]::Delete($testRoot)
}
