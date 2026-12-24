# where-am-i-stuck.ps1 - Daily blocker/stalled report (6 PM PT, Mon-Fri)
# Uses Outlook COM + Knowledge Base enrichment
$ErrorActionPreference = "Stop"
. "$PSScriptRoot\helpers.ps1"

$today = Get-Date
$dayName = $today.ToString("dddd")
$dateStr = $today.ToString("dddd, MMMM d, yyyy")
$nl = [System.Environment]::NewLine

$emails = Get-WeekEmails -Days 7 -Top 150
$sent   = Get-SentEmails -Days 7 -Top 50
$kbArticles = Get-KnowledgeArticles

$blockerKeywords = @("blocked", "blocking", "blocker", "waiting on", "depends on", "dependency", "gated", "cannot proceed", "stuck", "no progress", "holding up", "need from", "prerequisite", "at risk", "escalat")
$staleKeywords   = @("follow up", "following up", "checking in", "any update", "circling back", "pending", "still waiting", "no response", "reminder", "nudge", "no movement", "stalled")

$blocked = @()
$stale   = @()

foreach ($msg in $emails) {
    $text = ($msg.Subject + " " + $msg.Preview).ToLower()
    $from = $msg.SenderName
    $date = $msg.ReceivedTime.ToString("MMM d")
    foreach ($kw in $blockerKeywords) {
        if ($text -match [regex]::Escape($kw)) {
            $blocked += @{ Subject = $msg.Subject; From = $from; Date = $date; Signal = $kw }
            break
        }
    }
    foreach ($kw in $staleKeywords) {
        if ($text -match [regex]::Escape($kw)) {
            $stale += @{ Subject = $msg.Subject; From = $from; Date = $date; Signal = $kw }
            break
        }
    }
}

$ns = Get-OutlookNamespace
$inbox = $ns.GetDefaultFolder(6)
$cutoff = (Get-Date).AddDays(-3)
$filter = "[ReceivedTime] >= '" + $cutoff.ToString("g") + "' AND [UnRead] = True"
$items = $inbox.Items
$items.Sort("[ReceivedTime]", $true)
$restricted = $items.Restrict($filter)
$unread = @()
$count = 0
foreach ($item in $restricted) {
    if ($count -ge 20) { break }
    $imp = ""
    if ($item.Importance -eq 2) { $imp = " [HIGH]" }
    $unread += @{ Subject = $item.Subject; From = $item.SenderName; Date = $item.ReceivedTime.ToString("MMM d"); Imp = $imp }
    $count++
}

$unanswered = @()
foreach ($s in $sent) {
    $replySubj = "RE: " + $s.Subject
    $found = $false
    foreach ($msg in $emails) {
        if ($msg.Subject -eq $replySubj -or $msg.Subject -eq $s.Subject) {
            if ($msg.ReceivedTime -gt $s.SentOn) { $found = $true; break }
        }
    }
    if (-not $found -and $s.To -ne "Mohanraj Ganesan" -and $s.To -ne "moganesan@microsoft.com") {
        $unanswered += @{ Subject = $s.Subject; To = $s.To; Date = $s.SentOn.ToString("MMM d") }
    }
}

$titleStr = "WHERE I'M STUCK - as of " + $dateStr

$html = "<!DOCTYPE html><html><head><style>"
$html += "body { font-family: Segoe UI, Arial, sans-serif; max-width: 820px; margin: 0 auto; padding: 20px; background: #f5f5f5; }"
$html += ".container { background: white; border-radius: 8px; padding: 30px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }"
$html += "h1 { color: #0078d4; font-size: 20px; margin-bottom: 25px; }"
$html += "h2 { color: #323130; font-size: 15px; margin-top: 28px; margin-bottom: 12px; }"
$html += "table { border-collapse: collapse; width: 100%; margin: 10px 0 20px 0; }"
$html += "th { background: #0078d4; color: white; padding: 8px 12px; text-align: left; font-size: 13px; }"
$html += "td { border: 1px solid #edebe9; padding: 8px 12px; font-size: 13px; vertical-align: top; }"
$html += "tr:nth-child(even) { background: #fafafa; }"
$html += "ul { padding-left: 20px; margin: 8px 0; }"
$html += "li { margin: 6px 0; font-size: 13px; line-height: 1.5; }"
$html += ".action-box { background: #fff4ce; border-left: 4px solid #ffb900; padding: 14px 18px; margin: 25px 0 15px 0; }"
$html += ".action-box strong { font-size: 14px; }"
$html += ".action-box ol { margin: 10px 0 0 0; padding-left: 20px; }"
$html += ".action-box li { margin: 5px 0; font-size: 13px; }"
$html += ".footer { margin-top: 30px; padding-top: 15px; border-top: 1px solid #edebe9; color: #a19f9d; font-size: 11px; }"
$html += "</style></head><body><div class='container'>"
$html += "<h1>" + $titleStr + "</h1>"

$html += "<h2>BLOCKED (action needed from others)</h2>"
if ($blocked.Count -eq 0) {
    $html += "<p style='color:#605e5c;font-size:13px;'>No blocker signals detected in this week's email.</p>"
} else {
    $html += "<table><tr><th>#</th><th>Item</th><th>Waiting On</th><th>Since</th><th>Impact</th><th>KB Context</th></tr>"
    $i = 1
    foreach ($b in ($blocked | Select-Object -First 10)) {
        $ctx = Get-KnowledgeContext -SearchText $b.Subject -MaxSnippetLength 150 -MaxResults 1 -Articles $kbArticles
        if (-not $ctx) { $ctx = "—" }
        $html += "<tr><td>" + $i + "</td><td><strong>" + $b.Subject + "</strong></td><td>" + $b.From + "</td><td>~" + $b.Date + "</td><td>signal: " + $b.Signal + "</td><td style='font-size:11px;color:#605e5c;'>" + $ctx + "</td></tr>"
        $i++
    }
    $html += "</table>"
}

$html += "<h2>STALLED (no movement)</h2>"
if ($stale.Count -eq 0) {
    $html += "<p style='color:#605e5c;font-size:13px;'>No stale thread signals detected.</p>"
} else {
    $html += "<ul>"
    foreach ($s in ($stale | Select-Object -First 10)) {
        $ctx = Get-KnowledgeContext -SearchText $s.Subject -MaxSnippetLength 150 -MaxResults 1 -Articles $kbArticles
        $ctxHtml = ""
        if ($ctx) { $ctxHtml = "<br/><span style='font-size:11px;color:#605e5c;'>KB: " + $ctx + "</span>" }
        $html += "<li><strong>" + $s.Subject + "</strong> - " + $s.From + " (" + $s.Date + ") [signal: " + $s.Signal + "]" + $ctxHtml + "</li>"
    }
    $html += "</ul>"
}

$html += "<h2>UNANSWERED (awaiting my reply)</h2>"
$hasItems = $false
if ($unread.Count -gt 0) {
    $hasItems = $true
    $html += "<ul>"
    foreach ($u in ($unread | Select-Object -First 12)) {
        $html += "<li><strong>" + $u.From + "</strong> - " + $u.Subject + " (" + $u.Date + ", unread)" + $u.Imp + "</li>"
    }
    $html += "</ul>"
}
if ($unanswered.Count -gt 0) {
    $hasItems = $true
    $html += "<p style='font-size:13px;margin-top:12px;'><strong>Sent by me with no reply:</strong></p><ul>"
    foreach ($u in ($unanswered | Select-Object -First 8)) {
        $html += "<li><strong>" + $u.To + "</strong> - " + $u.Subject + " (sent " + $u.Date + ")</li>"
    }
    $html += "</ul>"
}
if (-not $hasItems) {
    $html += "<p style='color:#605e5c;font-size:13px;'>Inbox clear - no unread or unanswered items.</p>"
}

$topActions = @()
foreach ($u in ($unread | Select-Object -First 3)) {
    $topActions += "<li><strong>Reply to " + $u.From + "</strong> - " + $u.Subject + " (" + $u.Date + ", unread)" + $u.Imp + "</li>"
}
if ($topActions.Count -lt 3) {
    foreach ($b in ($blocked | Select-Object -First (3 - $topActions.Count))) {
        $topActions += "<li><strong>Follow up on:</strong> " + $b.Subject + " - waiting on " + $b.From + "</li>"
    }
}
if ($topActions.Count -lt 3) {
    foreach ($s in ($stale | Select-Object -First (3 - $topActions.Count))) {
        $topActions += "<li><strong>Nudge:</strong> " + $s.Subject + " - " + $s.From + "</li>"
    }
}

$nextDay = "TOMORROW"
if ($dayName -eq "Friday") { $nextDay = "MONDAY" }

$html += "<div class='action-box'><strong>TOP 3 ACTIONS FOR " + $nextDay + "</strong><ol>"
if ($topActions.Count -eq 0) {
    $html += "<li>No urgent actions detected - you are clear.</li>"
} else {
    foreach ($a in $topActions) { $html += $a }
}
$html += "</ol></div>"

$html += "<div class='footer'>Generated by MohanOS on " + (Get-Date).ToString("f") + "</div>"
$html += "</div></body></html>"

$subject = "MohanOS - Where I'm Stuck - " + $today.ToString("MMM d, yyyy")
Send-ReportEmail -Subject $subject -HtmlBody $html

Write-Host ("Where I'm Stuck report saved as an unsent Outlook draft for " + $dateStr) -ForegroundColor Green