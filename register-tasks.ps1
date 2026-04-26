# register-tasks.ps1 - Register all 5 scheduled reports in Windows Task Scheduler
$ErrorActionPreference = "Stop"
$ScriptDir = $PSScriptRoot

Write-Host "=== MohanOS - Task Scheduler Setup ===" -ForegroundColor Cyan

$tasks = @(
    @{
        Name        = "MohanOS-DailyBriefing"
        Script      = "daily-briefing.ps1"
        Description = "Morning daily briefing email - calendar, emails, priorities"
        Time        = "07:00"
        DaysOfWeek  = @("Monday","Tuesday","Wednesday","Thursday","Friday")
    },
    @{
        Name        = "MohanOS-DecisionTracker"
        Script      = "decision-tracker.ps1"
        Description = "Evening decision tracker - resolved, pending, stale decisions"
        Time        = "17:00"
        DaysOfWeek  = @("Monday","Tuesday","Wednesday","Thursday","Friday")
    },
    @{
        Name        = "MohanOS-WhereAmIStuck"
        Script      = "where-am-i-stuck.ps1"
        Description = "Daily blocker and stalled thread report"
        Time        = "18:00"
        DaysOfWeek  = @("Monday","Tuesday","Wednesday","Thursday","Friday")
    },
    @{
        Name        = "MohanOS-WeeklyNarrative"
        Script      = "weekly-narrative.ps1"
        Description = "Saturday leadership narrative - accomplishments, risks, summary"
        Time        = "08:00"
        DaysOfWeek  = @("Saturday")
    },
    @{
        Name        = "MohanOS-WeeklyStrategy"
        Script      = "weekly-strategy.ps1"
        Description = "Sunday strategic review - priorities, stalled items, focus"
        Time        = "20:00"
        DaysOfWeek  = @("Sunday")
    },
    @{
        Name        = "MohanOS-TomorrowsPrep"
        Script      = "tomorrows-prep.ps1"
        Description = "Daily tomorrow prep - calendar conflicts, meetings to set up, activity metrics"
        Time        = "19:00"
        DaysOfWeek  = @("Monday","Tuesday","Wednesday","Thursday","Friday")
    }
)

foreach ($task in $tasks) {
    $scriptPath = Join-Path $ScriptDir $task.Script

    $existing = Get-ScheduledTask -TaskName $task.Name -ErrorAction SilentlyContinue
    if ($existing) {
        Unregister-ScheduledTask -TaskName $task.Name -Confirm:$false
        Write-Host "  Removed existing: $($task.Name)" -ForegroundColor Yellow
    }

    $action = New-ScheduledTaskAction -Execute "powershell.exe" -Argument ("-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File " + '"' + $scriptPath + '"') -WorkingDirectory $ScriptDir

    $trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek $task.DaysOfWeek -At $task.Time

    $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -RunOnlyIfNetworkAvailable -ExecutionTimeLimit (New-TimeSpan -Minutes 10)

    $principal = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive -RunLevel Limited

    Register-ScheduledTask -TaskName $task.Name -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Description $task.Description -Force | Out-Null

    $daysStr = $task.DaysOfWeek -join ", "
    Write-Host "  Registered: $($task.Name) - $daysStr at $($task.Time) PT" -ForegroundColor Green
}

Write-Host ""
Write-Host "=== All tasks registered (Pacific Time with DST) ===" -ForegroundColor Cyan
Write-Host ""
Get-ScheduledTask -TaskName "MohanOS-*" | Format-Table TaskName, State -AutoSize