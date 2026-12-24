# tomorrows-prep.ps1 - Tomorrow's Prep report (7 PM PT, Mon-Fri)
# Calendar conflicts, meeting suggestions, follow-up signals, activity metrics
$ErrorActionPreference = "Stop"
. "$PSScriptRoot\helpers.ps1"

$today = Get-Date
$tomorrow = $today.Date.AddDays(1)
$tomorrowName = $tomorrow.ToString("dddd, MMMM d, yyyy")
$dayName = $today.ToString("dddd")
$dateStr = $today.ToString("dddd, MMMM d, yyyy")
$nl = [System.Environment]::NewLine

# --- Data collection ---
$tomorrowCal = Get-TomorrowCalendar
$todayCal    = Get-TodayCalendar
$sentToday   = Get-SentEmails -Days 1 -Top 50
$sentWeek    = Get-SentEmails -Days 7 -Top 100
$emailsToday = Get-RecentEmails -Hours 16 -Top 60
$emailsWeek  = Get-WeekEmails -Days 7 -Top 150
$kbArticles  = Get-KnowledgeArticles

# ============================================================
# SECTION 1: Tomorrow's Calendar + Conflict Detection
# ============================================================
$calSection = ""
$conflicts = @()

# Sort by start time
$sorted = $tomorrowCal | Sort-Object Start

# Detect overlaps
for ($i = 0; $i -lt $sorted.Count; $i++) {
    for ($j = $i + 1; $j -lt $sorted.Count; $j++) {
        if ($sorted[$j].Start -lt $sorted[$i].End) {
            $conflicts += [PSCustomObject]@{
                MeetingA = $sorted[$i].Subject
                TimeA    = $sorted[$i].Start.ToString("h:mm tt") + " - " + $sorted[$i].End.ToString("h:mm tt")
                MeetingB = $sorted[$j].Subject
                TimeB    = $sorted[$j].Start.ToString("h:mm tt") + " - " + $sorted[$j].End.ToString("h:mm tt")
            }
        }
    }
}

# Back-to-back detection (gap < 5 min)
$backToBack = @()
for ($i = 0; $i -lt ($sorted.Count - 1); $i++) {
    $gap = ($sorted[$i + 1].Start - $sorted[$i].End).TotalMinutes
    if ($gap -ge 0 -and $gap -lt 5) {
        $backToBack += [PSCustomObject]@{
            First  = $sorted[$i].Subject
            Second = $sorted[$i + 1].Subject
            Gap    = [math]::Round($gap, 0)
        }
    }
}

$totalHours = 0
if ($sorted.Count -gt 0) {
    $totalHours = ($sorted | Measure-Object -Property Duration -Sum).Sum / 60
}

# ============================================================
# SECTION 2: Meetings to Set Up (from conversations/follow-ups)
# ============================================================
$meetingKeywords = @("let's schedule", "set up a meeting", "sync up", "let's meet", "schedule a call", "book time", "find time", "put time on", "calendar invite", "follow up meeting", "let's discuss", "let's connect", "circle back", "touch base", "deep dive", "working session")
$followUpKeywords = @("follow up", "following up", "action item", "next step", "to do", "need to", "will do", "i'll send", "will send", "let me", "i'll set up", "plan to", "we should", "agreed to")

$meetingSuggestions = @()
$followUps = @()

# Scan recent emails for meeting setup signals
$allRecent = @($emailsToday) + @($sentToday)
foreach ($msg in $allRecent) {
    $text = ""
    if ($msg.PSObject.Properties.Name -contains "Preview") {
        $text = ($msg.Subject + " " + $msg.Preview).ToLower()
    } else {
        $text = $msg.Subject.ToLower()
    }
    $from = ""
    if ($msg.PSObject.Properties.Name -contains "SenderName") { $from = $msg.SenderName }
    elseif ($msg.PSObject.Properties.Name -contains "To") { $from = "To: " + $msg.To }

    foreach ($kw in $meetingKeywords) {
        if ($text -match [regex]::Escape($kw)) {
            $date = ""
            if ($msg.PSObject.Properties.Name -contains "ReceivedTime") { $date = $msg.ReceivedTime.ToString("MMM d") }
            elseif ($msg.PSObject.Properties.Name -contains "SentOn") { $date = $msg.SentOn.ToString("MMM d") }
            $meetingSuggestions += @{ Subject = $msg.Subject; From = $from; Date = $date; Signal = $kw }
            break
        }
    }
    foreach ($kw in $followUpKeywords) {
        if ($text -match [regex]::Escape($kw)) {
            $date = ""
            if ($msg.PSObject.Properties.Name -contains "ReceivedTime") { $date = $msg.ReceivedTime.ToString("MMM d") }
            elseif ($msg.PSObject.Properties.Name -contains "SentOn") { $date = $msg.SentOn.ToString("MMM d") }
            $followUps += @{ Subject = $msg.Subject; From = $from; Date = $date; Signal = $kw }
            break
        }
    }
}

# Deduplicate by subject
$meetingSuggestions = $meetingSuggestions | Sort-Object { $_.Subject } -Unique
$followUps = $followUps | Sort-Object { $_.Subject } -Unique

# ============================================================
# SECTION 3: Activity Metrics
# ============================================================
$emailsSentToday = $sentToday.Count
$emailsSentWeek  = $sentWeek.Count
$emailsRecvToday = $emailsToday.Count
$emailsRecvWeek  = $emailsWeek.Count
$meetingsToday   = $todayCal.Count
$meetingsTomorrow = $tomorrowCal.Count

$todayMeetingHours = 0
if ($todayCal.Count -gt 0) {
    $todayMeetingHours = ($todayCal | Measure-Object -Property Duration -Sum).Sum / 60
}

# Unread count
$unreadToday = @($emailsToday | Where-Object { $_.UnRead }).Count
$unreadWeek  = @($emailsWeek | Where-Object { $_.UnRead }).Count

# High priority this week
$highPriWeek = @($emailsWeek | Where-Object { $_.Importance -eq 2 }).Count

# Reply rate estimate: sent emails as % of received
$replyRateToday = 0
if ($emailsRecvToday -gt 0) { $replyRateToday = [math]::Round(($emailsSentToday / $emailsRecvToday) * 100, 0) }
$replyRateWeek = 0
if ($emailsRecvWeek -gt 0) { $replyRateWeek = [math]::Round(($emailsSentWeek / $emailsRecvWeek) * 100, 0) }

# ============================================================
# BUILD HTML REPORT
# ============================================================
$html = "<!DOCTYPE html><html><head><style>"
$html += "body { font-family: Segoe UI, Arial, sans-serif; max-width: 860px; margin: 0 auto; padding: 20px; background: #f5f5f5; }"
$html += ".container { background: white; border-radius: 8px; padding: 30px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }"
$html += "h1 { color: #0078d4; font-size: 20px; margin-bottom: 25px; }"
$html += "h2 { color: #323130; font-size: 15px; margin-top: 28px; margin-bottom: 12px; border-bottom: 2px solid #edebe9; padding-bottom: 6px; }"
$html += "table { border-collapse: collapse; width: 100%; margin: 10px 0 20px 0; }"
$html += "th { background: #0078d4; color: white; padding: 8px 12px; text-align: left; font-size: 13px; }"
$html += "td { border: 1px solid #edebe9; padding: 8px 12px; font-size: 13px; vertical-align: top; }"
$html += "tr:nth-child(even) { background: #fafafa; }"
$html += "ul { padding-left: 20px; margin: 8px 0; }"
$html += "li { margin: 6px 0; font-size: 13px; line-height: 1.5; }"
$html += ".conflict-box { background: #fde7e9; border-left: 4px solid #d13438; padding: 12px 16px; margin: 10px 0; }"
$html += ".btb-box { background: #fff4ce; border-left: 4px solid #ffb900; padding: 12px 16px; margin: 10px 0; }"
$html += ".action-box { background: #e6f7e9; border-left: 4px solid #107c10; padding: 14px 18px; margin: 25px 0 15px 0; }"
$html += ".action-box strong { font-size: 14px; }"
$html += ".action-box ol { margin: 10px 0 0 0; padding-left: 20px; }"
$html += ".action-box li { margin: 5px 0; font-size: 13px; }"
$html += ".metric-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; margin: 12px 0 20px 0; }"
$html += ".metric-card { background: #f3f2f1; border-radius: 6px; padding: 14px; text-align: center; }"
$html += ".metric-val { font-size: 28px; font-weight: 700; color: #0078d4; }"
$html += ".metric-sub { font-size: 18px; color: #605e5c; margin-left: 4px; }"
$html += ".metric-label { font-size: 12px; color: #605e5c; margin-top: 4px; }"
$html += ".footer { margin-top: 30px; padding-top: 15px; border-top: 1px solid #edebe9; color: #a19f9d; font-size: 11px; }"
$html += "</style></head><body><div class='container'>"

$titleStr = "TOMORROW'S PREP - " + $tomorrowName
$html += "<h1>" + $titleStr + "</h1>"
$html += "<p style='color:#605e5c;font-size:13px;margin-top:-15px;'>Prepared on " + $dateStr + " at " + $today.ToString("h:mm tt") + " PT</p>"

# --- Tomorrow's Schedule ---
$html += "<h2>TOMORROW'S SCHEDULE (" + $meetingsTomorrow + " meetings, " + [math]::Round($totalHours, 1) + " hrs)</h2>"

if ($sorted.Count -eq 0) {
    $html += "<p style='color:#605e5c;font-size:13px;'>No meetings on the calendar for tomorrow. Open day!</p>"
} else {
    $html += "<table><tr><th>Time</th><th>Meeting</th><th>Organizer</th><th>Location</th><th>KB Context</th></tr>"
    foreach ($evt in $sorted) {
        $startTime = $evt.Start.ToString("h:mm tt")
        $endTime   = $evt.End.ToString("h:mm tt")
        $loc = $evt.Location
        if (-not $loc) { $loc = "-" }
        $ctx = Get-KnowledgeContext -SearchText $evt.Subject -MaxSnippetLength 120 -MaxResults 1 -Articles $kbArticles
        if (-not $ctx) { $ctx = "-" }
        $html += "<tr><td>" + $startTime + " - " + $endTime + "</td><td><strong>" + $evt.Subject + "</strong></td><td>" + $evt.Organizer + "</td><td>" + $loc + "</td><td style='font-size:11px;color:#605e5c;'>" + $ctx + "</td></tr>"
    }
    $html += "</table>"
}

# --- Conflicts ---
if ($conflicts.Count -gt 0) {
    $html += "<div class='conflict-box'><strong style='color:#d13438;'>CONFLICTS DETECTED (" + $conflicts.Count + ")</strong><ul style='margin:8px 0 0 0;'>"
    foreach ($c in $conflicts) {
        $html += "<li><strong>" + $c.MeetingA + "</strong> (" + $c.TimeA + ") overlaps with <strong>" + $c.MeetingB + "</strong> (" + $c.TimeB + ")</li>"
    }
    $html += "</ul></div>"
} else {
    if ($sorted.Count -gt 0) {
        $html += "<p style='color:#107c10;font-size:13px;'>No calendar conflicts detected.</p>"
    }
}

# --- Back-to-back ---
if ($backToBack.Count -gt 0) {
    $html += "<div class='btb-box'><strong style='color:#986f0b;'>BACK-TO-BACK (" + $backToBack.Count + ")</strong><ul style='margin:8px 0 0 0;'>"
    foreach ($b in $backToBack) {
        $gapTxt = "no gap"
        if ($b.Gap -gt 0) { $gapTxt = $b.Gap.ToString() + " min gap" }
        $html += "<li><strong>" + $b.First + "</strong> then <strong>" + $b.Second + "</strong> (" + $gapTxt + ")</li>"
    }
    $html += "</ul></div>"
}

# --- Meetings to Set Up ---
$html += "<h2>MEETINGS TO SET UP (from conversations)</h2>"
if ($meetingSuggestions.Count -eq 0) {
    $html += "<p style='color:#605e5c;font-size:13px;'>No meeting setup signals detected in today's conversations.</p>"
} else {
    $html += "<table><tr><th>#</th><th>Topic</th><th>With</th><th>Date</th><th>Signal</th></tr>"
    $i = 1
    foreach ($m in ($meetingSuggestions | Select-Object -First 10)) {
        $html += "<tr><td>" + $i + "</td><td><strong>" + $m.Subject + "</strong></td><td>" + $m.From + "</td><td>" + $m.Date + "</td><td style='font-size:11px;'>" + $m.Signal + "</td></tr>"
        $i++
    }
    $html += "</table>"
}

# --- Follow-ups ---
$html += "<h2>FOLLOW-UPS PENDING</h2>"
if ($followUps.Count -eq 0) {
    $html += "<p style='color:#605e5c;font-size:13px;'>No follow-up signals detected.</p>"
} else {
    $html += "<ul>"
    foreach ($f in ($followUps | Select-Object -First 12)) {
        $ctx = Get-KnowledgeContext -SearchText $f.Subject -MaxSnippetLength 120 -MaxResults 1 -Articles $kbArticles
        $ctxHtml = ""
        if ($ctx) { $ctxHtml = "<br/><span style='font-size:11px;color:#605e5c;'>KB: " + $ctx + "</span>" }
        $html += "<li><strong>" + $f.Subject + "</strong> - " + $f.From + " (" + $f.Date + ") [" + $f.Signal + "]" + $ctxHtml + "</li>"
    }
    $html += "</ul>"
}

# --- Activity Metrics ---
$html += "<h2>ACTIVITY METRICS</h2>"
$html += "<div class='metric-grid'>"

$html += "<div class='metric-card'><div><span class='metric-val'>" + $emailsSentToday + "</span><span class='metric-sub'>/ " + $emailsSentWeek + "</span></div><div class='metric-label'>Emails Sent (today / week)</div></div>"
$html += "<div class='metric-card'><div><span class='metric-val'>" + $emailsRecvToday + "</span><span class='metric-sub'>/ " + $emailsRecvWeek + "</span></div><div class='metric-label'>Emails Received (today / week)</div></div>"
$html += "<div class='metric-card'><div><span class='metric-val'>" + $replyRateToday + "%</span><span class='metric-sub'>/ " + $replyRateWeek + "%</span></div><div class='metric-label'>Response Ratio (today / week)</div></div>"
$html += "<div class='metric-card'><div><span class='metric-val'>" + $unreadToday + "</span><span class='metric-sub'>/ " + $unreadWeek + "</span></div><div class='metric-label'>Unread (today / week)</div></div>"
$html += "<div class='metric-card'><div><span class='metric-val'>" + $meetingsToday + "</span><span class='metric-sub'>/ " + [math]::Round($todayMeetingHours, 1) + " hrs</span></div><div class='metric-label'>Meetings Today</div></div>"
$html += "<div class='metric-card'><div><span class='metric-val'>" + $meetingsTomorrow + "</span><span class='metric-sub'>/ " + [math]::Round($totalHours, 1) + " hrs</span></div><div class='metric-label'>Meetings Tomorrow</div></div>"
$html += "<div class='metric-card'><div><span class='metric-val'>" + $highPriWeek + "</span></div><div class='metric-label'>High Priority Emails (week)</div></div>"
$html += "<div class='metric-card'><div><span class='metric-val'>" + $followUps.Count + "</span></div><div class='metric-label'>Follow-up Threads Detected</div></div>"

$html += "</div>"

# --- Top Actions for Tomorrow ---
$topActions = @()
if ($conflicts.Count -gt 0) {
    foreach ($c in ($conflicts | Select-Object -First 2)) {
        $topActions += "<li><strong>Resolve conflict:</strong> " + $c.MeetingA + " vs " + $c.MeetingB + " - decline or reschedule one</li>"
    }
}
if ($meetingSuggestions.Count -gt 0) {
    foreach ($m in ($meetingSuggestions | Select-Object -First (3 - $topActions.Count))) {
        if ($topActions.Count -ge 3) { break }
        $topActions += "<li><strong>Schedule:</strong> " + $m.Subject + " with " + $m.From + "</li>"
    }
}
if ($followUps.Count -gt 0 -and $topActions.Count -lt 3) {
    foreach ($f in ($followUps | Select-Object -First (3 - $topActions.Count))) {
        if ($topActions.Count -ge 3) { break }
        $topActions += "<li><strong>Follow up:</strong> " + $f.Subject + " - " + $f.From + "</li>"
    }
}

$html += "<div class='action-box'><strong>TOP ACTIONS BEFORE TOMORROW</strong><ol>"
if ($topActions.Count -eq 0) {
    $html += "<li>No urgent prep actions detected - you are set for tomorrow.</li>"
} else {
    foreach ($a in $topActions) { $html += $a }
}
$html += "</ol></div>"

$html += "<div class='footer'>Generated by MohanOS on " + (Get-Date).ToString("f") + "</div>"
$html += "</div></body></html>"

$subject = "MohanOS - Tomorrow's Prep - " + $tomorrow.ToString("MMM d, yyyy")
Send-ReportEmail -Subject $subject -HtmlBody $html

Write-Host ("Tomorrow's Prep report saved as an unsent Outlook draft for " + $tomorrowName) -ForegroundColor Green
