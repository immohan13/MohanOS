$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "..\helpers.ps1")

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw $Message }
}

$originalRecipient = $env:MOHANOS_REPORT_RECIPIENT
$script:OutlookCalls = 0
$script:Mail = $null

function Get-OutlookApp {
    $script:OutlookCalls++
    $app = [PSCustomObject]@{}
    $app | Add-Member ScriptMethod CreateItem {
        param($ItemType)
        $script:Mail = [PSCustomObject]@{
            Subject = ""
            HTMLBody = ""
            To = ""
            SaveCalls = 0
            SendCalls = 0
        }
        $script:Mail | Add-Member ScriptMethod Save { $this.SaveCalls++ }
        $script:Mail | Add-Member ScriptMethod Send { $this.SendCalls++ }
        return $script:Mail
    }
    return $app
}

try {
    foreach ($recipient in @($null, "", "   ")) {
        $env:MOHANOS_REPORT_RECIPIENT = $recipient
        $rejected = $false
        try {
            Send-ReportEmail -Subject "Test" -HtmlBody "<p>Test</p>"
        } catch {
            if ($_.Exception.Message -notlike "Set MOHANOS_REPORT_RECIPIENT*") { throw }
            $rejected = $true
        }
        Assert-True $rejected "Missing or whitespace-only recipient must be rejected."
    }
    Assert-True ($script:OutlookCalls -eq 0) "Invalid configuration must not create Outlook objects."

    $env:MOHANOS_REPORT_RECIPIENT = "configured@example.com"
    Send-ReportEmail -Subject "Test subject" -HtmlBody "<p>Test body</p>"
    Assert-True ($script:Mail.To -eq "configured@example.com") "Configured recipient was not used."
    Assert-True ($script:Mail.Subject -eq "Test subject" -and $script:Mail.HTMLBody -eq "<p>Test body</p>") "Report content was changed."
    Assert-True ($script:Mail.SaveCalls -eq 1 -and $script:Mail.SendCalls -eq 0) "Default behavior must save without sending."

    Send-ReportEmail -Subject "Test" -HtmlBody "Test" -Recipient "override@example.com" -Send:$false
    Assert-True ($script:Mail.To -eq "override@example.com") "Explicit recipient must override environment configuration."
    Assert-True ($script:Mail.SaveCalls -eq 1 -and $script:Mail.SendCalls -eq 0) "Explicit false must not send."

    Send-ReportEmail -Subject "Test" -HtmlBody "Test" -Send
    Assert-True ($script:Mail.SendCalls -eq 1 -and $script:Mail.SaveCalls -eq 0) "Sending must require explicit opt-in."

    $script:Mail | Add-Member ScriptMethod Save { throw "Draft save failed" } -Force
    $failedMail = $script:Mail
    function Get-OutlookApp {
        $app = [PSCustomObject]@{ Mail = $failedMail }
        $app | Add-Member ScriptMethod CreateItem { param($ItemType) return $this.Mail }
        return $app
    }
    $saveFailed = $false
    try {
        Send-ReportEmail -Subject "Test" -HtmlBody "Test"
    } catch {
        if ($_.Exception.Message -notlike "*Draft save failed*") { throw }
        $saveFailed = $true
    }
    Assert-True $saveFailed "Draft save failures must propagate to the caller."
    Write-Output "PASS: recipient validation, unsent drafts, explicit sending, and save failure propagation (mock Outlook only)."
} finally {
    $env:MOHANOS_REPORT_RECIPIENT = $originalRecipient
}
