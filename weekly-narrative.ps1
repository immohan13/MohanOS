# weekly-narrative.ps1 - Leadership update email (Saturday 8 AM PT)
# Uses Outlook COM + Knowledge Base enrichment
$ErrorActionPreference = "Stop"
. "$PSScriptRoot\helpers.ps1"

$today = Get-Date
$weekOf = $today.AddDays(-6).ToString("MMM d")
$weekEnd = $today.ToString("MMM d, yyyy")
$nl = [System.Environment]::NewLine

$emails = Get-WeekEmails -Days 7 -Top 100
$events = Get-WeekCalendar -DaysBack 7
$sent   = Get-SentEmails -Days 7 -Top 50
$kbArticles = Get-KnowledgeArticles

$winKeywords   = @("shipped", "launched", "completed", "delivered", "achieved", "unblocked", "resolved", "go-live", "live", "enabled", "approved", "closed", "graduated", "successful")
$riskKeywords  = @("blocked", "at risk", "delayed", "slipped", "missed", "regression", "broken", "failed", "escalat", "concern", "worried", "urgent")

$wins  = @()
$risks = @()

foreach ($msg in $emails) {
    $text = ($msg.Subject + " " + $msg.Preview).ToLower()
    $from = $msg.SenderName
    $date = $msg.ReceivedTime.ToString("MMM d")
    foreach ($kw in $winKeywords) {
        if ($text -match [regex]::Escape($kw)) {
            $wins += @{ Subject = $msg.Subject; From = $from; Date = $date; Signal = $kw }
            break
        }
    }
    foreach ($kw in $riskKeywords) {
        if ($text -match [regex]::Escape($kw)) {
            $risks += @{ Subject = $msg.Subject; From = $from; Date = $date; Signal = $kw }
            break
        }
    }
}

$meetingSubjects = $events | ForEach-Object { $_.Subject }
$topThemes = $meetingSubjects | Group-Object | Sort-Object Count -Descending | Select-Object -First 10

$body = ""
$body += "## KEY ACCOMPLISHMENTS (" + $wins.Count + " signals detected)" + $nl + $nl
if ($wins.Count -eq 0) { $body += "No explicit win signals detected in email this week." + $nl + $nl }
else {
    foreach ($w in ($wins | Select-Object -First 12)) {
        $ctx = Get-KnowledgeContext -SearchText $w.Subject -MaxSnippetLength 200 -MaxResults 1 -Articles $kbArticles
        $body += "- [WIN] **" + $w.Subject + "** - " + $w.From + " - " + $w.Date + " (signal: " + $w.Signal + ")" + $nl
        if ($ctx) { $body += "  - KB: " + $ctx + $nl }
    }
    $body += $nl
}

$body += "## RISKS AND BLOCKERS (" + $risks.Count + " signals detected)" + $nl + $nl
if ($risks.Count -eq 0) { $body += "No risk signals detected." + $nl + $nl }
else {
    foreach ($r in ($risks | Select-Object -First 12)) {
        $ctx = Get-KnowledgeContext -SearchText $r.Subject -MaxSnippetLength 200 -MaxResults 1 -Articles $kbArticles
        $body += "- [RISK] **" + $r.Subject + "** - " + $r.From + " - " + $r.Date + " (signal: " + $r.Signal + ")" + $nl
        if ($ctx) { $body += "  - KB: " + $ctx + $nl }
    }
    $body += $nl
}

$body += "## TOP MEETING THEMES" + $nl + $nl
foreach ($theme in ($topThemes | Select-Object -First 8)) {
    $body += "- **" + $theme.Name + "** - " + $theme.Count + " occurrence(s)" + $nl
}
$body += $nl

$body += "## ACTIVITY SUMMARY" + $nl + $nl
$body += "- **" + $events.Count + "** meetings attended" + $nl
$body += "- **" + $emails.Count + "** emails received" + $nl
$body += "- **" + $sent.Count + "** emails sent" + $nl
$body += "- **" + $wins.Count + "** win signals | **" + $risks.Count + "** risk signals" + $nl

$titleStr = "WEEKLY NARRATIVE - Week of " + $weekOf + " to " + $weekEnd
$subject = "Weekly Narrative - Week of " + $weekOf + " to " + $weekEnd
$html = ConvertTo-HtmlReport -Title $titleStr -MarkdownBody $body
Send-ReportEmail -Subject $subject -HtmlBody $html

Write-Host "Weekly narrative saved as an unsent Outlook draft" -ForegroundColor Green