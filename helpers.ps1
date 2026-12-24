# helpers.ps1 - Shared functions for MohanOS scripts
# Uses Outlook COM automation + Knowledge Base integration

$script:KnowledgeBasePath = "C:\Users\moganesan\Downloads\my-knowledge-base"

function Get-KnowledgeArticles {
    <# Load all wiki articles into memory as searchable objects #>
    $wikiPath = Join-Path $script:KnowledgeBasePath "wiki"
    if (-not (Test-Path $wikiPath)) { return @() }
    $articles = @()
    Get-ChildItem $wikiPath -Filter "*.md" | Where-Object { $_.Name -ne "INDEX.md" } | ForEach-Object {
        $content = Get-Content $_.FullName -Raw -ErrorAction SilentlyContinue
        if ($content) {
            $title = ""
            if ($content -match "^#\s+(.+)") { $title = $Matches[1] }
            $articles += [PSCustomObject]@{
                Name    = $_.BaseName
                Title   = $title
                Content = $content
                Path    = $_.FullName
            }
        }
    }
    return $articles
}

function Get-KnowledgeContext {
    <# Search wiki articles for text matching a subject/topic. Returns relevant snippets. #>
    param(
        [string]$SearchText,
        [int]$MaxSnippetLength = 300,
        [int]$MaxResults = 2,
        [PSCustomObject[]]$Articles = $null
    )
    if (-not $Articles) { $Articles = Get-KnowledgeArticles }
    if ($Articles.Count -eq 0) { return "" }

    $searchWords = ($SearchText -replace '[^\w\s]', '' -split '\s+') | Where-Object { $_.Length -ge 4 }
    if ($searchWords.Count -eq 0) { return "" }

    $scored = @()
    foreach ($article in $Articles) {
        $score = 0
        $lowerContent = $article.Content.ToLower()
        foreach ($word in $searchWords) {
            $w = $word.ToLower()
            $matches = [regex]::Matches($lowerContent, [regex]::Escape($w))
            $score += $matches.Count
        }
        if ($score -gt 0) {
            $scored += [PSCustomObject]@{ Article = $article; Score = $score }
        }
    }

    if ($scored.Count -eq 0) { return "" }

    $top = $scored | Sort-Object Score -Descending | Select-Object -First $MaxResults
    $snippets = @()
    foreach ($hit in $top) {
        $lines = $hit.Article.Content -split "`n"
        $bestLine = ""
        $bestScore = 0
        foreach ($line in $lines) {
            if ($line -match "^#" -or $line.Trim().Length -lt 10) { continue }
            $lineScore = 0
            foreach ($word in $searchWords) {
                if ($line -match [regex]::Escape($word)) { $lineScore++ }
            }
            if ($lineScore -gt $bestScore) {
                $bestScore = $lineScore
                $bestLine = $line.Trim()
            }
        }
        if ($bestLine.Length -gt $MaxSnippetLength) {
            $bestLine = $bestLine.Substring(0, $MaxSnippetLength) + "..."
        }
        if ($bestLine) {
            $snippets += "[" + $hit.Article.Title + "] " + $bestLine
        }
    }
    return ($snippets -join " | ")
}

function Get-KnowledgeForBucket {
    <# Get standing context for a strategic bucket from the knowledge base #>
    param(
        [string]$BucketName,
        [string[]]$Keywords,
        [PSCustomObject[]]$Articles = $null
    )
    if (-not $Articles) { $Articles = Get-KnowledgeArticles }
    $allKeywords = @($BucketName) + $Keywords
    return Get-KnowledgeContext -SearchText ($allKeywords -join " ") -MaxSnippetLength 400 -MaxResults 3 -Articles $Articles
}

function Get-OutlookApp {
    try {
        $ol = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Outlook.Application")
    } catch {
        $ol = New-Object -ComObject Outlook.Application
    }
    return $ol
}

function Get-OutlookNamespace {
    $ol = Get-OutlookApp
    return $ol.GetNamespace("MAPI")
}

function Get-TodayCalendar {
    $ns = Get-OutlookNamespace
    $cal = $ns.GetDefaultFolder(9)
    $start = (Get-Date).Date
    $end = $start.AddDays(1)
    $filter = "[Start] >= '" + $start.ToString("g") + "' AND [Start] < '" + $end.ToString("g") + "'"
    $items = $cal.Items
    $items.Sort("[Start]")
    $items.IncludeRecurrences = $true
    $restricted = $items.Restrict($filter)
    $results = @()
    foreach ($item in $restricted) {
        $results += [PSCustomObject]@{
            Subject   = $item.Subject
            Start     = $item.Start
            End       = $item.End
            Duration  = $item.Duration
            Location  = $item.Location
            Organizer = $item.Organizer
        }
    }
    return $results
}

function Get-TomorrowCalendar {
    $ns = Get-OutlookNamespace
    $cal = $ns.GetDefaultFolder(9)
    $start = (Get-Date).Date.AddDays(1)
    $end = $start.AddDays(1)
    $filter = "[Start] >= '" + $start.ToString("g") + "' AND [Start] < '" + $end.ToString("g") + "'"
    $items = $cal.Items
    $items.Sort("[Start]")
    $items.IncludeRecurrences = $true
    $restricted = $items.Restrict($filter)
    $results = @()
    foreach ($item in $restricted) {
        $results += [PSCustomObject]@{
            Subject   = $item.Subject
            Start     = $item.Start
            End       = $item.End
            Duration  = $item.Duration
            Location  = $item.Location
            Organizer = $item.Organizer
        }
    }
    return $results
}

function Get-RecentEmails {
    param([int]$Hours = 12, [int]$Top = 50)
    $ns = Get-OutlookNamespace
    $inbox = $ns.GetDefaultFolder(6)
    $cutoff = (Get-Date).AddHours(-$Hours)
    $filter = "[ReceivedTime] >= '" + $cutoff.ToString("g") + "'"
    $items = $inbox.Items
    $items.Sort("[ReceivedTime]", $true)
    $restricted = $items.Restrict($filter)
    $results = @()
    $count = 0
    foreach ($item in $restricted) {
        if ($count -ge $Top) { break }
        $preview = ""
        try { $preview = $item.Body.Substring(0, [Math]::Min(200, $item.Body.Length)) } catch {}
        $results += [PSCustomObject]@{
            Subject      = $item.Subject
            SenderName   = $item.SenderName
            ReceivedTime = $item.ReceivedTime
            UnRead       = $item.UnRead
            Importance   = $item.Importance
            Preview      = $preview
            ConversationID = $item.ConversationID
        }
        $count++
    }
    return $results
}

function Get-SentEmails {
    param([int]$Days = 1, [int]$Top = 20)
    $ns = Get-OutlookNamespace
    $sent = $ns.GetDefaultFolder(5)
    $cutoff = (Get-Date).AddDays(-$Days)
    $filter = "[SentOn] >= '" + $cutoff.ToString("g") + "'"
    $items = $sent.Items
    $items.Sort("[SentOn]", $true)
    $restricted = $items.Restrict($filter)
    $results = @()
    $count = 0
    foreach ($item in $restricted) {
        if ($count -ge $Top) { break }
        $results += [PSCustomObject]@{
            Subject  = $item.Subject
            SentOn   = $item.SentOn
            To       = $item.To
        }
        $count++
    }
    return $results
}

function Get-WeekEmails {
    param([int]$Days = 7, [int]$Top = 100)
    $ns = Get-OutlookNamespace
    $inbox = $ns.GetDefaultFolder(6)
    $cutoff = (Get-Date).AddDays(-$Days)
    $filter = "[ReceivedTime] >= '" + $cutoff.ToString("g") + "'"
    $items = $inbox.Items
    $items.Sort("[ReceivedTime]", $true)
    $restricted = $items.Restrict($filter)
    $results = @()
    $count = 0
    foreach ($item in $restricted) {
        if ($count -ge $Top) { break }
        $preview = ""
        try { $preview = $item.Body.Substring(0, [Math]::Min(200, $item.Body.Length)) } catch {}
        $results += [PSCustomObject]@{
            Subject      = $item.Subject
            SenderName   = $item.SenderName
            ReceivedTime = $item.ReceivedTime
            UnRead       = $item.UnRead
            Importance   = $item.Importance
            Preview      = $preview
            Body         = $item.Body
            ConversationID = $item.ConversationID
        }
        $count++
    }
    return $results
}

function Get-WeekCalendar {
    param([int]$DaysBack = 7)
    $ns = Get-OutlookNamespace
    $cal = $ns.GetDefaultFolder(9)
    $start = (Get-Date).AddDays(-$DaysBack).Date
    $end = (Get-Date).Date.AddDays(1)
    $filter = "[Start] >= '" + $start.ToString("g") + "' AND [Start] < '" + $end.ToString("g") + "'"
    $items = $cal.Items
    $items.Sort("[Start]")
    $items.IncludeRecurrences = $true
    $restricted = $items.Restrict($filter)
    $results = @()
    foreach ($item in $restricted) {
        $results += [PSCustomObject]@{
            Subject   = $item.Subject
            Start     = $item.Start
            End       = $item.End
            Duration  = $item.Duration
            Location  = $item.Location
            Organizer = $item.Organizer
        }
    }
    return $results
}

function Send-ReportEmail {
    param(
        [string]$Subject,
        [string]$HtmlBody,
        [string]$Recipient = $env:MOHANOS_REPORT_RECIPIENT,
        [switch]$Send
    )
    if ([string]::IsNullOrWhiteSpace($Recipient)) {
        throw "Set MOHANOS_REPORT_RECIPIENT or pass -Recipient before creating a report email."
    }
    $ol = Get-OutlookApp
    $mail = $ol.CreateItem(0)
    $mail.Subject = $Subject
    $mail.HTMLBody = $HtmlBody
    $mail.To = $Recipient
    if ($Send) {
        $mail.Send()
    } else {
        $mail.Save()
    }
}

function ConvertTo-HtmlReport {
    param([string]$Title, [string]$MarkdownBody)
    $nl = [System.Environment]::NewLine
    $html = "<!DOCTYPE html><html><head><style>"
    $html += "body { font-family: Segoe UI, Arial, sans-serif; max-width: 800px; margin: 0 auto; padding: 20px; background: #f5f5f5; }"
    $html += ".container { background: white; border-radius: 8px; padding: 30px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }"
    $html += "h1 { color: #0078d4; border-bottom: 3px solid #0078d4; padding-bottom: 10px; }"
    $html += "h2 { color: #323130; margin-top: 25px; }"
    $html += "h3 { color: #605e5c; }"
    $html += "li { margin: 4px 0; }"
    $html += ".footer { margin-top: 30px; padding-top: 15px; border-top: 1px solid #edebe9; color: #a19f9d; font-size: 12px; }"
    $html += "</style></head><body><div class='container'>"
    $html += "<h1>" + $Title + "</h1>"
    $lines = $MarkdownBody -split $nl
    foreach ($line in $lines) {
        if ($line -match "^### (.+)") { $html += "<h3>" + $Matches[1] + "</h3>" }
        elseif ($line -match "^## (.+)") { $html += "<h2>" + $Matches[1] + "</h2>" }
        elseif ($line -match "^- (.+)") {
            $content = $Matches[1] -replace "\*\*(.+?)\*\*", "<strong>`$1</strong>"
            $html += "<li>" + $content + "</li>"
        }
        elseif ($line.Trim() -ne "") {
            $content = $line -replace "\*\*(.+?)\*\*", "<strong>`$1</strong>"
            $html += "<p>" + $content + "</p>"
        }
    }
    $html += "<div class='footer'>Generated by MohanOS on " + (Get-Date).ToString("f") + "</div>"
    $html += "</div></body></html>"
    return $html
}
