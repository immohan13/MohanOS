# weekly-strategy.ps1 - ESS strategic review email (Sunday 8 PM PT)
# Uses Outlook COM + Knowledge Base enrichment
$ErrorActionPreference = "Stop"
. "$PSScriptRoot\helpers.ps1"

$today = Get-Date
$weekOf = $today.AddDays(-6).ToString("MMM d")
$weekEnd = $today.ToString("MMM d, yyyy")
$nl = [System.Environment]::NewLine

$emails = Get-WeekEmails -Days 7 -Top 150
$events = Get-WeekCalendar -DaysBack 7
$sent   = Get-SentEmails -Days 7 -Top 50
$kbArticles = Get-KnowledgeArticles

$buckets = @(
    @{ Name = "DA Convergence";     Keywords = @("convergence", "DA ", "dynamics", "copilot studio", "unified") },
    @{ Name = "Customer Execution"; Keywords = @("customer", "deployment", "go-live", "onboard", "adoption", "EBC") },
    @{ Name = "Ecosystem/Partners"; Keywords = @("partner", "ISV", "ecosystem", "ADP", "ServiceNow", "Workday", "SuccessFactors", "Zendesk") },
    @{ Name = "Evals & Quality";    Keywords = @("eval", "quality", "regression", "test", "accuracy", "grounding") },
    @{ Name = "Connected Agents";   Keywords = @("connected agent", "multi-agent", "orchestrat", "agent mesh", "copilot agent") },
    @{ Name = "Team & Org";         Keywords = @("team", "hiring", "org ", "reorg", "headcount", "capacity", "pod") },
    @{ Name = "Capacity & Infra";   Keywords = @("GPU", "capacity", "infra", "throttl", "quota", "scale", "latency") }
)

$bucketResults = @{}
foreach ($b in $buckets) { $bucketResults[$b.Name] = @() }

foreach ($msg in $emails) {
    $text = ($msg.Subject + " " + $msg.Preview).ToLower()
    $from = $msg.SenderName
    $date = $msg.ReceivedTime.ToString("MMM d")
    foreach ($b in $buckets) {
        foreach ($kw in $b.Keywords) {
            if ($text -match [regex]::Escape($kw.ToLower())) {
                $bucketResults[$b.Name] += @{ Subject = $msg.Subject; From = $from; Date = $date }
                break
            }
        }
    }
}

$staleKeywords = @("follow up", "following up", "checking in", "any update", "circling back", "pending", "still waiting", "no response")
$staleThreads = @()
foreach ($msg in $emails) {
    $text = ($msg.Subject + " " + $msg.Preview).ToLower()
    foreach ($kw in $staleKeywords) {
        if ($text -match [regex]::Escape($kw)) {
            $staleThreads += @{ Subject = $msg.Subject; From = $msg.SenderName; Date = $msg.ReceivedTime.ToString("MMM d") }
            break
        }
    }
}

$body = ""
$body += "## STRATEGIC PRIORITY TRACKER" + $nl + $nl
foreach ($b in $buckets) {
    $items = $bucketResults[$b.Name]
    $kbCtx = Get-KnowledgeForBucket -BucketName $b.Name -Keywords $b.Keywords -Articles $kbArticles
    $body += "### " + $b.Name + " (" + $items.Count + " signals)" + $nl
    if ($kbCtx) { $body += "KB Context: " + $kbCtx + $nl + $nl }
    if ($items.Count -eq 0) {
        $body += "No activity detected." + $nl + $nl
    } else {
        foreach ($item in ($items | Select-Object -First 8)) {
            $body += "- " + $item.Subject + " - " + $item.From + " (" + $item.Date + ")" + $nl
        }
        $body += $nl
    }
}

$body += "## STALE THREADS (" + $staleThreads.Count + " detected)" + $nl + $nl
if ($staleThreads.Count -eq 0) { $body += "No stale thread signals." + $nl + $nl }
else {
    foreach ($s in ($staleThreads | Select-Object -First 10)) {
        $body += "- **" + $s.Subject + "** - " + $s.From + " (" + $s.Date + ")" + $nl
    }
    $body += $nl
}

$body += "## MEETING LOAD ANALYSIS" + $nl + $nl
$dayGroups = $events | Group-Object { $_.Start.ToShortDateString() }
foreach ($dg in $dayGroups) {
    $body += "- " + $dg.Name + ": " + $dg.Count + " meeting(s)" + $nl
}
$body += $nl

$body += "## WEEKLY STATS" + $nl + $nl
$body += "- **" + $events.Count + "** total meetings" + $nl
$body += "- **" + $emails.Count + "** emails received" + $nl
$body += "- **" + $sent.Count + "** emails sent" + $nl
$body += "- **" + $staleThreads.Count + "** stale thread signals" + $nl

$titleStr = "WEEKLY STRATEGY - Week of " + $weekOf + " to " + $weekEnd
$subject = "Weekly Strategy Review - Week of " + $weekOf + " to " + $weekEnd
$html = ConvertTo-HtmlReport -Title $titleStr -MarkdownBody $body
Send-ReportEmail -Subject $subject -HtmlBody $html

Write-Host "Weekly strategy saved as an unsent Outlook draft" -ForegroundColor Green