#requires -Version 5.1
<#
.SYNOPSIS
  TWCO Microsoft 365 forwarding audit. Read-only Exchange queries.
.DESCRIPTION
  Default: interactive sign-in. For automation supply Organization,
  AppId and CertificateThumbprint. Optional Graph mail uses a separate
  certificate-authenticated sender app. No passwords in this file.
  Exit codes: 0 success, 1 fatal/delivery failure, 2 incomplete audit.
.EXAMPLE
  .\M365-ForwardingReport.ps1 -TenantName 'Example Client'
.EXAMPLE
  .\M365-ForwardingReport.ps1 -Organization 'example.onmicrosoft.com' -AppId 'APP-GUID' -CertificateThumbprint 'THUMBPRINT' -TenantName 'Example Client'
#>
[CmdletBinding(DefaultParameterSetName='Interactive')]
param(
    [Parameter(ParameterSetName='Interactive')][string]$AdminUPN,
    [Parameter(Mandatory,ParameterSetName='Scheduled')][string]$Organization,
    [Parameter(Mandatory,ParameterSetName='Scheduled')][guid]$AppId,
    [Parameter(Mandatory,ParameterSetName='Scheduled')][string]$CertificateThumbprint,
    [string]$TenantName,
    [string]$OutputFolder = (Join-Path $PSScriptRoot 'Reports'),
    [switch]$SendEmail,
    [string]$MailTenantId,
    [string]$MailAppId,
    [string]$MailCertificateThumbprint,
    [string]$MailFrom,
    [string[]]$MailTo
)
$ErrorActionPreference = 'Stop'
$connected = $false
$graphConnected = $false
$errorsFound = New-Object 'System.Collections.Generic.List[object]'
$mailboxRows = New-Object 'System.Collections.Generic.List[object]'
$inboxRows = New-Object 'System.Collections.Generic.List[object]'
$transportRows = New-Object 'System.Collections.Generic.List[object]'
$scanned = 0
$rulesChecked = 0
$exitCode = 0
$started = Get-Date
$runStamp = $started.ToString('yyyyMMdd_HHmmss_fff')

function Add-AuditError {
    param([string]$Stage,[string]$Target,[string]$Detail)
    $errorsFound.Add([pscustomobject]@{Stage=$Stage; Target=$Target; Detail=$Detail})
    Write-Warning ("${Stage} - ${Target}: $Detail")
}
function Format-Targets {
    param($Values)
    # Exchange may return SMTP or legacy Exchange recipient representations.
    return ((@($Values) | Where-Object { $_ } | ForEach-Object { [string]$_ }) -join '; ')
}
function Encode-Html {
    param($Value)
    return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}
function New-HtmlTable {
    param([object[]]$Rows,[string[]]$Columns)
    if ($Rows.Count -eq 0) { return '<p style="color:#566579">No matching records returned.</p>' }
    $s = New-Object System.Text.StringBuilder
    [void]$s.Append('<table style="width:100%;border-collapse:collapse;font-size:13px;" cellpadding="8" cellspacing="0"><thead><tr>')
    foreach ($c in $Columns) {
        [void]$s.Append('<th style="background:#002454;color:#fff;text-align:left;vertical-align:top;border:1px solid #d6e0ec">')
        [void]$s.Append((Encode-Html $c))
        [void]$s.Append('</th>')
    }
    [void]$s.Append('</tr></thead><tbody>')
    $i = 0
    foreach ($r in $Rows) {
        $bg = if (($i % 2) -eq 0) {'#ffffff'} else {'#f0f5fa'}
        [void]$s.Append("<tr style=`"background:$bg`">")
        foreach ($c in $Columns) {
            [void]$s.Append('<td style="border:1px solid #d6e0ec;vertical-align:top;overflow-wrap:anywhere;white-space:pre-wrap">')
            [void]$s.Append((Encode-Html $r.$c))
            [void]$s.Append('</td>')
        }
        [void]$s.Append('</tr>')
        $i++
    }
    [void]$s.Append('</tbody></table>')
    return $s.ToString()
}
try {
    if ($SendEmail -and (-not $MailTenantId -or -not $MailAppId -or -not $MailCertificateThumbprint -or -not $MailFrom -or -not $MailTo)) {
        throw 'SendEmail requires MailTenantId, MailAppId, MailCertificateThumbprint, MailFrom and MailTo.'
    }
    $null = New-Item -ItemType Directory -Path $OutputFolder -Force
    $OutputFolder = (Resolve-Path -LiteralPath $OutputFolder).ProviderPath
    Import-Module ExchangeOnlineManagement -ErrorAction Stop
    if ($PSCmdlet.ParameterSetName -eq 'Scheduled') {
        Connect-ExchangeOnline -Organization $Organization -AppId $AppId.ToString() -CertificateThumbprint $CertificateThumbprint -ShowBanner:$false -ErrorAction Stop
    } elseif ($AdminUPN) {
        Connect-ExchangeOnline -UserPrincipalName $AdminUPN -ShowBanner:$false -ErrorAction Stop
    } else {
        Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
    }
    $connected = $true
    if (-not $TenantName) {
        $TenantName = if ($Organization) { $Organization } else { 'Connected Microsoft 365 tenant' }
    }
    $mailboxes = @()
    try {
        $mailboxes = @(Get-Mailbox -ResultSize Unlimited -ErrorAction Stop)
        $scanned = $mailboxes.Count
        if ($scanned -eq 0) {
            Add-AuditError 'Mailbox enumeration' 'Tenant' 'No mailboxes returned; confirm permissions and tenant.'
        }
    } catch {
        Add-AuditError 'Mailbox enumeration' 'Tenant' $_.Exception.Message
    }
    foreach ($m in $mailboxes) {
        $address = [string]$m.PrimarySmtpAddress
        Write-Host "Checking $address"
        if ($m.ForwardingAddress -or $m.ForwardingSmtpAddress) {
            $destination = ''
            $configuredSMTP = ([string]$m.ForwardingSmtpAddress -replace '(?i)^smtp:','')
            if ($m.ForwardingAddress) {
                try {
                    $recipient = Get-Recipient -Identity $m.ForwardingAddress -ErrorAction Stop
                    $destination = [string]$recipient.PrimarySmtpAddress
                    if ($recipient.ExternalEmailAddress) {
                        $destination += ' (external target: ' + ([string]$recipient.ExternalEmailAddress -replace '(?i)^smtp:','') + ')'
                    }
                    if (-not $destination) { throw 'Recipient has no SMTP address.' }
                } catch {
                    $destination = '[Unresolved] ' + [string]$m.ForwardingAddress
                    Add-AuditError 'Forwarding recipient resolution' $address $_.Exception.Message
                }
            } else {
                $destination = $configuredSMTP
            }
            $mailboxRows.Add([pscustomobject][ordered]@{
                'Mailbox'=$address
                'Name'=[string]$m.DisplayName
                'Type'=[string]$m.RecipientTypeDetails
                'Effective destination'=$destination
                'Configured SMTP'=$configuredSMTP
                'Keep copy'= if ($m.DeliverToMailboxAndForward) {'Yes'} else {'No'}
            })
        }
        try {
            if (-not $address) { throw 'Mailbox returned without a primary SMTP address.' }
            $rules = @(Get-InboxRule -Mailbox $address -IncludeHidden -ResultSize Unlimited -ErrorAction Stop)
            $rulesChecked++
            foreach ($rule in $rules) {
                if ($rule.ForwardTo -or $rule.RedirectTo -or $rule.ForwardAsAttachmentTo) {
                    $inboxRows.Add([pscustomobject][ordered]@{
                        'Mailbox'=$address
                        'Rule'=[string]$rule.Name
                        'Enabled'= if ($rule.Enabled) {'Yes'} else {'No'}
                        'Forward to'=(Format-Targets $rule.ForwardTo)
                        'Redirect to'=(Format-Targets $rule.RedirectTo)
                        'Forward as attachment'=(Format-Targets $rule.ForwardAsAttachmentTo)
                        'Description'=[string]$rule.Description
                    })
                }
            }
        } catch {
            Add-AuditError 'Inbox rules' $address $_.Exception.Message
        }
    }
    try {
        $transportRules = @(Get-TransportRule -ResultSize Unlimited -ErrorAction Stop)
        foreach ($rule in $transportRules) {
            if ($rule.RedirectMessageTo -or $rule.BlindCopyTo -or $rule.CopyTo -or $rule.AddToRecipients) {
                $transportRows.Add([pscustomobject][ordered]@{
                    'Rule'=[string]$rule.Name
                    'State'=[string]$rule.State
                    'Mode'=[string]$rule.Mode
                    'Redirect to'=(Format-Targets $rule.RedirectMessageTo)
                    'BCC to'=(Format-Targets $rule.BlindCopyTo)
                    'CC to'=(Format-Targets $rule.CopyTo)
                    'Add recipients'=(Format-Targets $rule.AddToRecipients)
                    'Description'=[string]$rule.Description
                })
            }
        }
    } catch {
        Add-AuditError 'Mail flow rules' 'Tenant' $_.Exception.Message
    }

    $status = if ($errorsFound.Count) {'INCOMPLETE - review scan errors'} else {'Completed - no retrieval errors'}
    $statusColor = if ($errorsFound.Count) {'#a52b20'} else {'#24734b'}
    if ($errorsFound.Count) { $exitCode = 2 }
    $safeTenant = Encode-Html $TenantName
    $safeStatus = Encode-Html $status
    $endTime = Encode-Html ((Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz'))
    $startTime = Encode-Html ($started.ToString('yyyy-MM-dd HH:mm:ss zzz'))
    $enabledRules = @($inboxRows | Where-Object { $_.Enabled -eq 'Yes' }).Count
    $mailboxTable = New-HtmlTable -Rows ($mailboxRows.ToArray()) -Columns @('Mailbox','Name','Type','Effective destination','Configured SMTP','Keep copy')
    $inboxTable = New-HtmlTable -Rows ($inboxRows.ToArray()) -Columns @('Mailbox','Rule','Enabled','Forward to','Redirect to','Forward as attachment','Description')
    $transportTable = New-HtmlTable -Rows ($transportRows.ToArray()) -Columns @('Rule','State','Mode','Redirect to','BCC to','CC to','Add recipients','Description')
    $errorTable = New-HtmlTable -Rows ($errorsFound.ToArray()) -Columns @('Stage','Target','Detail')
    $html = @"
<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Microsoft 365 Forwarding Audit - $safeTenant</title></head>
<body style="font-family:Segoe UI,Arial,sans-serif;color:#172b42;background:#f4f7fa;margin:0;padding:18px">
<div style="max-width:1350px;margin:auto;background:#fff;padding:24px;border:1px solid #d6e0ec">
<div style="background:#002454;color:#fff;padding:22px">
<div style="font-size:13px;letter-spacing:1px">THE WELL CONNECTED OFFICE</div>
<h1 style="font-size:26px;margin:8px 0">Microsoft 365 Email Forwarding Audit</h1>
<div style="font-size:20px">$safeTenant</div>
</div>
<p style="color:#566579;font-size:13px">Started $startTime &nbsp; | &nbsp; Finished $endTime</p>
<p style="font-size:18px;color:$statusColor;font-weight:bold">$safeStatus</p>
<table style="border-collapse:collapse;width:100%;background:#eaf1f8" cellpadding="12"><tr>
<td><strong>$scanned</strong><br>Mailboxes enumerated</td>
<td><strong>$rulesChecked / $scanned</strong><br>Inbox rule scans completed</td>
<td><strong>$($mailboxRows.Count)</strong><br>Mailbox forwarding</td>
<td><strong>$enabledRules / $($inboxRows.Count)</strong><br>Enabled / total inbox rules</td>
<td><strong>$($transportRows.Count)</strong><br>Mail flow rules</td>
<td><strong>$($errorsFound.Count)</strong><br>Scan errors</td>
</tr></table>
<h2 style="color:#002454">1. Mailbox forwarding</h2>
<p>Includes internal and external configured recipients. A separate SMTP value is shown even if an Exchange recipient takes precedence. Keep copy = No means the mailbox does not retain a copy via this forwarding setting.</p>
$mailboxTable
<h2 style="color:#002454">2. Inbox forwarding and redirect rules</h2>
<p>Includes disabled rules and hidden rules returned by Exchange. Rule descriptions show applicable conditions. Destination strings may include Exchange identifiers.</p>
$inboxTable
<h2 style="color:#002454">3. Organization-wide mail flow rules</h2>
<p>Includes redirect and added-recipient actions. Review state, mode and conditions before assuming a rule sends mail.</p>
$transportTable
<h2 style="color:#002454">4. Audit exceptions</h2>
<p>Any retrieval error means this audit is incomplete; do not interpret missing records as absence of forwarding.</p>
$errorTable
<p style="color:#566579;font-size:12px;border-top:1px solid #d6e0ec;padding-top:15px">Confidential - authorized IT staff only. This configuration inventory does not verify actual delivery, forwarding policy enforcement, client-only rules, or downstream forwarding chains. A completed scan is not a guarantee that no forwarding exists outside the queried scope.</p>
</div></body></html>
"@
    $safeFileTenant = ($TenantName -replace '[^a-zA-Z0-9._-]','_').Trim('.')
    if (-not $safeFileTenant) { $safeFileTenant = 'Tenant' }
    $reportPath = Join-Path $OutputFolder "M365-Forwarding-${safeFileTenant}-$runStamp.html"
    [System.IO.File]::WriteAllText($reportPath, $html, (New-Object System.Text.UTF8Encoding($false)))
    Write-Host "Report saved: $reportPath"
    Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop
    $connected = $false

    if ($SendEmail) {
        Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
        Connect-MgGraph -TenantId $MailTenantId -ClientId $MailAppId -CertificateThumbprint $MailCertificateThumbprint -ContextScope Process -NoWelcome -ErrorAction Stop
        $graphConnected = $true
        $fileBytes = [IO.File]::ReadAllBytes($reportPath)
        if ($fileBytes.Length -gt 2MB) { throw 'Report exceeds the script 2 MB attachment limit. The HTML file remains saved locally.' }
        $recipients = @($MailTo | ForEach-Object { @{emailAddress=@{address=$_}} })
        $message = @{
            message = @{
                subject = "M365 Forwarding Audit - $TenantName - $status - $($started.ToString('yyyy-MM-dd'))"
                body = @{contentType='HTML'; content="<p><strong>$safeTenant</strong></p><p>$safeStatus</p><p>Mailboxes: $scanned; inbox rule scans: $rulesChecked; configured mailbox forwarding: $($mailboxRows.Count); inbox forwarding rules: $($inboxRows.Count); mail flow rules: $($transportRows.Count); scan errors: $($errorsFound.Count).</p><p>See attached confidential HTML report.</p>"}
                toRecipients = $recipients
                attachments = @(@{
                    '@odata.type'='#microsoft.graph.fileAttachment'
                    name=[IO.Path]::GetFileName($reportPath)
                    contentType='text/html'
                    contentBytes=[Convert]::ToBase64String($fileBytes)
                })
            }
            saveToSentItems=$true
        }
        $sender = [Uri]::EscapeDataString($MailFrom)
        $null = Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/users/$sender/sendMail" -Body ($message | ConvertTo-Json -Depth 10) -ContentType 'application/json' -ErrorAction Stop
        Write-Host 'Graph accepted the email submission (not a delivery confirmation).'
    }
} catch {
    Write-Warning ("Fatal or email delivery error: " + $_.Exception.Message)
    $exitCode = 1
} finally {
    if ($connected) {
        try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop } catch { Write-Warning $_.Exception.Message }
    }
    if ($graphConnected) {
        try { Disconnect-MgGraph -ErrorAction Stop | Out-Null } catch { Write-Warning $_.Exception.Message }
    }
}
exit $exitCode
