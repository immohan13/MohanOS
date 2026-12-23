# Exec Assistant — Scheduled Reports

Automated email reports using Microsoft Graph API + Windows Task Scheduler.

## Setup
1. Run `setup-auth.ps1` once to authenticate (device code flow)
2. Run `register-tasks.ps1` to create Windows Task Scheduler entries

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
