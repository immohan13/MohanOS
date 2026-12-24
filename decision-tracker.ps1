# decision-tracker.ps1 - Evening decision report (5 PM PT, Mon-Fri)
# Uses Outlook COM + Knowledge Base enrichment
$ErrorActionPreference = "Stop"
. "$PSScriptRoot\helpers.ps1"

$today = Get-Date
$dateStr = $today.ToString("dddd, MMMM d, yyyy")

$emails = Get-WeekEmails -Days 7 -Top 100
$events = Get-WeekCalendar -DaysBack 7
$kbArticles = Get-KnowledgeArticles

$decisionKeywords = @("decided", "decision", "agreed", "approved", "go/no-go", "confirmed", "resolved", "signed off", "greenlit", "committed to", "alignment on", "will proceed", "moving forward with", "final call")
$pendingKeywords  = @("need to decide", "pending decision", "waiting for approval", "blocked on decision", "need alignment", "still open", "no decision yet", "tbd", "to be determined")
$staleKeywords    = @("checking back", "following up", "any update", "still waiting", "circling back", "reminder", "no response", "pending since")

$nl = [System.Environment]::NewLine
$resolved = @()
$pending  = @()
$stale    = @()

foreach ($msg in $emails) {
    $text = ($msg.Subject + " " + $msg.Preview).ToLower()
    $from = $msg.SenderName
    $date = $msg.ReceivedTime.ToString("MMM d")
    foreach ($kw in $decisionKeywords) {
        if ($text -match [regex]::Escape($kw)) {
            $resolved += @{ Subject = $msg.Subject; From = $from; Date = $date; Keyword = $kw }
            break
        }
    }
    foreach ($kw in $pendingKeywords) {
        if ($text -match [regex]::Escape($kw)) {
            $pending += @{ Subject = $msg.Subject; From = $from; Date = $date; Keyword = $kw }
            break
        }
    }
    foreach ($kw in $staleKeywords) {
        if ($text -match [regex]::Escape($kw)) {
            $stale += @{ Subject = $msg.Subject; From = $from; Date = $date; Keyword = $kw }
            break
        }
    }
}

foreach ($evt in $events) {
    $text = ($evt.Subject + " " + $evt.Body).ToLower()
    $date = $evt.Start.ToString("MMM d")
    $org  = $evt.Organizer
    foreach ($kw in $decisionKeywords) {
        if ($text -match [regex]::Escape($kw)) {
            $resolved += @{ Subject = $evt.Subject; From = $org; Date = $date; Keyword = $kw }
            break
        }
    }
}

$body = ""
$body += "## RESOLVED DECISIONS (" + $resolved.Count + " detected)" + $nl + $nl
if ($resolved.Count -eq 0) { $body += "No resolved decisions detected this week." + $nl + $nl }
else {
    foreach ($d in ($resolved | Select-Object -First 15)) {
        $ctx = Get-KnowledgeContext -SearchText $d.Subject -MaxSnippetLength 200 -MaxResults 1 -Articles $kbArticles
        $body += "- **" + $d.Subject + "** - " + $d.From + " - " + $d.Date + " (signal: " + $d.Keyword + ")" + $nl
        if ($ctx) { $body += "  - KB: " + $ctx + $nl }
    }
    $body += $nl
}

$body += "## PENDING DECISIONS (" + $pending.Count + " detected)" + $nl + $nl
if ($pending.Count -eq 0) { $body += "No pending decisions detected." + $nl + $nl }
else {
    foreach ($d in ($pending | Select-Object -First 15)) {
        $ctx = Get-KnowledgeContext -SearchText $d.Subject -MaxSnippetLength 200 -MaxResults 1 -Articles $kbArticles
        $body += "- **" + $d.Subject + "** - " + $d.From + " - " + $d.Date + " (signal: " + $d.Keyword + ")" + $nl
        if ($ctx) { $body += "  - KB: " + $ctx + $nl }
    }
    $body += $nl
}

$body += "## STALE / FOLLOW-UP NEEDED (" + $stale.Count + " detected)" + $nl + $nl
if ($stale.Count -eq 0) { $body += "No stale decisions detected." + $nl + $nl }
else {
    foreach ($d in ($stale | Select-Object -First 15)) {
        $ctx = Get-KnowledgeContext -SearchText $d.Subject -MaxSnippetLength 200 -MaxResults 1 -Articles $kbArticles
        $body += "- WARNING **" + $d.Subject + "** - " + $d.From + " - " + $d.Date + " (signal: " + $d.Keyword + ")" + $nl
        if ($ctx) { $body += "  - KB: " + $ctx + $nl }
    }
    $body += $nl
}

$body += "## SUMMARY" + $nl + $nl
$body += "- **" + $resolved.Count + "** resolved | **" + $pending.Count + "** pending | **" + $stale.Count + "** stale/follow-up" + $nl
$body += "- Scanned: **" + $emails.Count + "** emails + **" + $events.Count + "** meetings from last 7 days" + $nl

$subject = "Decision Tracker - " + $dateStr
$html = ConvertTo-HtmlReport -Title ("DECISION TRACKER - " + $dateStr) -MarkdownBody $body
Send-ReportEmail -Subject $subject -HtmlBody $html

Write-Host "Decision tracker saved as an unsent Outlook draft for $dateStr" -ForegroundColor Green