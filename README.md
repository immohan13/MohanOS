# Exec Assistant — Scheduled Reports

Automated email reports using Microsoft Graph API + Windows Task Scheduler.

## Setup
1. Run `setup-auth.ps1` once to authenticate (device code flow)
2. Run `register-tasks.ps1` to create Windows Task Scheduler entries

## Report email safety

Set `MOHANOS_REPORT_RECIPIENT` explicitly before running a report. There is no default recipient; missing or whitespace-only configuration raises an error before creating a report email.

```powershell
$env:MOHANOS_REPORT_RECIPIENT = "your-address@example.com"
.\daily-briefing.ps1
```

All report scripts, including scheduled runs, save unsent messages in Outlook Drafts. Review the recipient and contents in Outlook before sending. For scheduled runs, configure `MOHANOS_REPORT_RECIPIENT` in the task user's environment and restart the task session so it receives the setting.

The shared helper accepts `-Recipient` to override the environment setting. Only an explicit `-Send` switch on `Send-ReportEmail` sends a message; the bundled report scripts do not pass it. Drafts remain sensitive and are stored in the signed-in Outlook mailbox.

## Scheduled Reports
| Script | Schedule | Description |
|--------|----------|-------------|
| daily-briefing.ps1 | Mon–Fri 7:00 AM PT | Calendar, overnight emails, priorities |
| decision-tracker.ps1 | Mon–Fri 5:00 PM PT | Decisions: resolved, pending, stale, conflicting |
| weekly-narrative.ps1 | Saturday 8:00 AM PT | Week's accomplishments, decisions, risks, exec summary |
| weekly-strategy.ps1 | Sunday 8:00 PM PT | Strategic progress review, stalled items, next week focus |

## Token Management
- Tokens cached in `~/.graph-exec-assistant/` 
- Refresh token auto-renews; re-run `setup-auth.ps1` if auth expires

## License

Licensed under the [MIT License](LICENSE).
