# Incremental reading workflow

Common parameters: Account (SMTP), InitialFrom (ISO 8601 with explicit offset), StateDirectory, ReportDirectory. Use a dedicated runtime directory per account and preserve it across skill updates.

1. Status, then Scan. Reuse Pending Batch instead of resetting state.
2. List -Batch ID -Offset 0 -Limit 10; paginate with NextOffset.
3. Read -Batch ID -Index N -Offset 0 -Limit 6000; continue body pages as needed.
4. Deliver the authorized result. If generating a requested daily Markdown, preserve message Key and source Batch/Index, stable conversation IDs, actual coverage and date/timezone; distinguish author claims, proposals and completed actions. Do not save raw bodies or signatures unnecessarily.
5. Ack -Batch ID -Index N -Outcome reason [-SummaryFiles actual.md] only after successful verification. Exclude with a reason; Defer protected or currently unavailable content. Never acknowledge a failed summary.
6. Commit only with Remaining=0. Failed steps retain the same batch. The reader writes local state only and never changes Outlook mail.

## Generic optional relevance criteria

Include explicit assignments to the user, the user's own technical replies/coordination/actions, and material developments in matters already owned by the user. Exclude CC-only messages without responsibility, mass mail, empty thanks, unrelated HR/finance and independent duties of other people. Inclusion is a contextual AI decision, not a hardcoded keyword filter. Keep the user's sent replies. Do not infer ownership or closure from subject similarity or a thank-you.

## Recurring local agent prompt

Run this skill on this Windows PC using Classic Outlook COM/MAPI only. Use the configured account, cutoff, report timezone and independent state. Resume pending batches. Read and classify all authorized new messages under my relevance rules. If daily summaries are requested, write detailed dated Markdown with stable conversation IDs, source keys, coverage, actual user actions, others' feedback, plans versus results and next steps. Preserve prior files and human edits. Verify outputs before Ack, exclude with reasons, Defer unreadable messages, Commit only when Remaining=0. Do not write business systems, send or modify mail, parse attachments in bulk, or fall back to Outlook Web. Notify only meaningful developments or failures.

An agent must adapt this prompt to its own supported local recurring execution tool. Windows Task Scheduler scanning alone does not execute this AI prompt. Daily 20:00 is a configurable example, not a hardcoded timezone.

## Configured launcher examples

```powershell
$batch = (.\scripts\run-local.ps1 -Mode Scan | ConvertFrom-Json).Batch
.\scripts\run-local.ps1 -Mode List -Batch $batch -Offset 0 -Limit 10
.\scripts\run-local.ps1 -Mode Read -Batch $batch -Index 0 -Offset 0 -Limit 6000
# Only after real delivery and verification:
.\scripts\run-local.ps1 -Mode Ack -Batch $batch -Index 0 -Outcome 'Read result delivered and verified'
# For an unreadable message, use Defer instead of Ack.
.\scripts\run-local.ps1 -Mode Status
# Only when Remaining is zero:
.\scripts\run-local.ps1 -Mode Commit -Batch $batch
```

Do not copy the sample Ack automatically after scanning: real review comes first. The setup configuration is `%LOCALAPPDATA%/Classic Outlook Reader/config.json`; it refuses different existing configuration to protect prior state. Use one configured account for the launcher; direct reader calls allow separately isolated account directories.
