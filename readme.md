# Microsoft 365 Email Forwarding Audit

**The Well Connected Office (TWCO)**

## Overview

`M365-ForwardingReport.ps1` audits Exchange Online for configured email forwarding and generates a timestamped HTML report. It uses read-only Exchange commands and does not change forwarding settings.

The report includes:

- User and shared mailbox forwarding, including recipients and whether a local copy is retained.
- Inbox rules that forward, redirect or forward as an attachment, including disabled and hidden rules returned by Exchange.
- Organization-wide mail flow rules that redirect messages or add recipients.
- Mailbox scan counts and audit exceptions.

## Requirements

- Windows PowerShell 5.1 or a supported PowerShell version.
- ExchangeOnlineManagement module.
- An administrator or application with Exchange permissions to enumerate mailboxes, recipients, inbox rules and transport rules.
- Optional: Microsoft.Graph.Authentication module for email delivery.

Run Windows PowerShell as Administrator to install or update modules computer-wide:

```powershell
Install-Module ExchangeOnlineManagement -Scope AllUsers
# If already installed:
Update-Module ExchangeOnlineManagement -Scope AllUsers
# Optional, for automatic email delivery:
Install-Module Microsoft.Graph.Authentication -Scope AllUsers
```

## Manual execution

Save the script in `C:\Scripts\M365`, then run:

```powershell
cd C:\Scripts\M365
.\M365-ForwardingReport.ps1 -TenantName "Customer Name"
```

Sign in to the appropriate Microsoft 365 tenant when prompted. Confirm the selected account belongs to the customer named in the report. Use `-AdminUPN` to specify the sign-in account if desired.

The report is saved in the `Reports` directory beside the script. To override this location, add `-OutputFolder "C:\Reports\M365"`.

Example filename: `M365-Forwarding-Customer_Name-20261222_060000_000.html`.

## Unattended execution

For scheduled operation, configure certificate-based app-only authentication:

1. Register an application in the customer's Microsoft Entra tenant.
2. Create a suitable certificate and upload its public certificate to the application.
3. Grant the Office 365 Exchange Online application permission `Exchange.ManageAsApp` and administrator consent.
4. Assign the necessary Exchange RBAC permissions for `Get-Mailbox`, `Get-Recipient`, `Get-InboxRule` and `Get-TransportRule`. Use least privilege; Global Reader and View-Only Organization Management alone cannot run Get-InboxRule.
5. Ensure the Windows account running the task can access the certificate's private key. For the Exchange thumbprint method, install the certificate in that account's CurrentUser personal certificate store.

Example:

```powershell
.\M365-ForwardingReport.ps1 `
    -TenantName "Customer Name" `
    -Organization "customer.onmicrosoft.com" `
    -AppId "YOUR-APPLICATION-GUID" `
    -CertificateThumbprint "YOUR-CERTIFICATE-THUMBPRINT"
```

See [Microsoft's unattended Exchange authentication guide](https://learn.microsoft.com/en-us/powershell/exchange/app-only-auth-powershell-v2) for certificate requirements and application permissions.

## Optional automatic email delivery

Configure a separate certificate-authenticated Microsoft Graph application in the sending tenant, authorized to send from a dedicated reporting mailbox. Scope its Mail.Send access to that mailbox rather than granting unrestricted tenant-wide sending privileges.

Add the following parameters to the manual or unattended invocation:

| Parameter | Description |
|---|---|
| `-SendEmail` | Enables email delivery |
| `-MailTenantId` | Sending tenant's directory ID |
| `-MailAppId` | Sending application's client ID |
| `-MailCertificateThumbprint` | Sending application's certificate thumbprint |
| `-MailFrom` | Authorized sending mailbox |
| `-MailTo` | One or more authorized report recipient addresses |

Example with one recipient:

```powershell
.\M365-ForwardingReport.ps1 `
    -TenantName "Customer Name" `
    -Organization "customer.onmicrosoft.com" `
    -AppId "YOUR-EXCHANGE-APP-GUID" `
    -CertificateThumbprint "YOUR-EXCHANGE-CERT-THUMBPRINT" `
    -SendEmail `
    -MailTenantId "YOUR-MAIL-TENANT-ID" `
    -MailAppId "YOUR-MAIL-APP-GUID" `
    -MailCertificateThumbprint "YOUR-MAIL-CERT-THUMBPRINT" `
    -MailFrom "reports@example.com" `
    -MailTo "it@example.com"
```

The message contains a summary and attaches the HTML report. Attachments exceeding the script's 2 MB limit remain saved locally and cause an error. Graph acceptance does not guarantee final email delivery.

Reference: [Exchange Online application RBAC](https://learn.microsoft.com/en-us/exchange/permissions-exo/application-rbac).

## Windows Task Scheduler

Test the script manually before scheduling it. Create a task using these suggested settings:

| Setting | Value |
|---|---|
| Name | M365 Email Forwarding Audit - Customer Name |
| Trigger | Daily at 6:00 AM (or preferred interval) |
| Account | Dedicated account with certificate private-key access |
| Security | Run whether user is logged on or not |
| Program/script | `powershell.exe` |
| Start in | `C:\Scripts\M365` |
| Multiple instances | Do not start a new instance |

**Add arguments:**

```text
-NoProfile -NonInteractive -File "C:\Scripts\M365\M365-ForwardingReport.ps1" -TenantName "Customer Name" -Organization "customer.onmicrosoft.com" -AppId "YOUR-APP-GUID" -CertificateThumbprint "YOUR-CERT-THUMBPRINT"
```

Append the email parameters if desired. Run the task on demand and verify the report, email (if enabled), and Last Run Result.

## Exit codes

| Code | Meaning |
|---|---|
| 0 | Completed without retrieval errors |
| 1 | Fatal error or email submission failure |
| 2 | Report produced, but the audit is incomplete |

## Security and limitations

- Review audit exceptions; an incomplete scan is not evidence that forwarding is absent.
- This inventories configuration, not actual mail delivery, policy enforcement, downstream forwarding chains or client-only rules.
- Store reports securely and send only to authorized recipients.
- Protect and rotate certificates, and review application permissions regularly.
- Reports accumulate; configure a retention policy appropriate to the customer.
- The script has not been tested against a live customer tenant. Verify all three audit sections and optional email delivery before production scheduling.

