# daily-briefing.ps1 - Morning briefing email (7 AM PT, Mon-Fri)
# Uses Outlook COM + Knowledge Base enrichment
$ErrorActionPreference = "Stop"
. "$PSScriptRoot\helpers.ps1"

$today = Get-Date
$dayName = $today.ToString("dddd")
$dateStr = $today.ToString("dddd, MMMM d, yyyy")
$nl = [System.Environment]::NewLine

$calendar = Get-TodayCalendar
$emails   = Get-RecentEmails -Hours 16 -Top 40
$kbArticles = Get-KnowledgeArticles

# --- Today's Meetings with KB Context ---
$meetingSection = ""
$meetingSection += "## TODAY'S MEETINGS (" + $calendar.Count + " scheduled)" + $nl + $nl
if ($calendar.Count -eq 0) {
    $meetingSection += "No meetings on the calendar today." + $nl + $nl
} else {
    foreach ($evt in $calendar) {
        $startTime = $evt.Start.ToString("h:mm tt")
        $endTime   = $evt.End.ToString("h:mm tt")
        $meetingSection += "### " + $startTime + " - " + $endTime + ": " + $evt.Subject + $nl
        if ($evt.Organizer) { $meetingSection += "- Organizer: " + $evt.Organizer + $nl }
        if ($evt.Location)  { $meetingSection += "- Location: " + $evt.Location + $nl }

        $ctx = Get-KnowledgeContext -SearchText $evt.Subject -MaxSnippetLength 300 -MaxResults 2 -Articles $kbArticles
        if ($ctx) {
            $meetingSection += "- **KB Context:** " + $ctx + $nl
        }
        $meetingSection += $nl
    }
}

# --- Overnight Email Highlights ---
$emailSection = ""
$highPriority = $emails | Where-Object { $_.Importance -eq 2 -or $_.UnRead }
$emailSection += "## OVERNIGHT EMAIL (" + $emails.Count + " received, " + @($highPriority).Count + " need attention)" + $nl + $nl

$urgent = $emails | Where-Object { $_.Importance -eq 2 } | Select-Object -First 5
if ($urgent.Count -gt 0) {
    $emailSection += "### High Priority" + $nl
    foreach ($u in $urgent) {
        $emailSection += "- **" + $u.SenderName + "** - " + $u.Subject + " (" + $u.ReceivedTime.ToString("h:mm tt") + ")" + $nl
    }
    $emailSection += $nl
}

$unreadImportant = $emails | Where-Object { $_.UnRead -and $_.Importance -ne 2 } | Select-Object -First 10
if ($unreadImportant.Count -gt 0) {
    $emailSection += "### Unread" + $nl
    foreach ($u in $unreadImportant) {
        $emailSection += "- " + $u.SenderName + " - " + $u.Subject + " (" + $u.ReceivedTime.ToString("h:mm tt") + ")" + $nl
    }
    $emailSection += $nl
}

# --- KB-Powered Focus Areas ---
$focusSection = ""
$focusSection += "## FOCUS AREAS (from Knowledge Base)" + $nl + $nl
$meetingTopics = ($calendar | ForEach-Object { $_.Subject }) -join " "
$focusCtx = Get-KnowledgeContext -SearchText $meetingTopics -MaxSnippetLength 400 -MaxResults 3 -Articles $kbArticles
if ($focusCtx) {
    $focusSection += $focusCtx + $nl + $nl
} else {
    $focusSection += "No specific KB context matched today's agenda." + $nl + $nl
}

# --- Day Stats ---
$statsSection = ""
$statsSection += "## DAY AT A GLANCE" + $nl + $nl
$totalHours = ($calendar | Measure-Object -Property Duration -Sum).Sum / 60
$statsSection += "- **" + $calendar.Count + "** meetings (" + [math]::Round($totalHours, 1) + " hours)" + $nl
$statsSection += "- **" + $emails.Count + "** emails received (last 16 hrs)" + $nl
$statsSection += "- **" + @($urgent).Count + "** high priority" + $nl
$statsSection += "- **" + @($unreadImportant).Count + "** unread" + $nl

# --- Assemble and Send ---
$body = $meetingSection + $emailSection + $focusSection + $statsSection
$titleStr = "DAILY BRIEFING - " + $dateStr
$subject  = "MohanOS Daily Briefing - " + $dayName + ", " + $today.ToString("MMM d")
$html = ConvertTo-HtmlReport -Title $titleStr -MarkdownBody $body
Send-ReportEmail -Subject $subject -HtmlBody $html

Write-Host "Daily briefing saved as an unsent Outlook draft for $dateStr" -ForegroundColor Green
