# Remove Departed User Meetings - Azure Automation Setup Guide

## Overview

This guide walks you through running `Remove-DepartedUserMeetings.ps1` as an **Azure Automation runbook with a Managed Identity**. The runbook finds meetings organized by a departed employee (whose mailbox is already deleted) in all user mailboxes and deletes them via app-only Microsoft Graph.

### How It Works in Azure Automation

- **No CSV**: Scan is a report in the job **Output** stream (`MATCH:` lines + summary)
- **Remove** finds and deletes the matches directly with the same criteria
- **Remove without `-Execute`** is a dry run (the test) — `-WhatIf` cannot be passed from the portal
- **Managed Identity**: no certificates or secrets to manage

---

## Prerequisites

- **Azure Subscription** with permissions to create Automation Accounts
- **Microsoft 365 tenant** with Exchange Online
- **Global Administrator** or **Privileged Role Administrator** access
- **Exchange Recipient Administrator** (or higher) role assignment capability

---

## Step-by-Step Setup

### Step 1: Create Azure Automation Account

1. Sign in to the [Azure Portal](https://portal.azure.com)
2. Navigate to **Create a resource** → Search for **Automation**
3. Click **Create** on **Automation Account**
4. Configure:
   - **Subscription**: Select your subscription
   - **Resource Group**: Create new or use existing
   - **Name**: `AutomationAccount-DepartedMeetings` (or your preferred name)
   - **Region**: Select closest region
   - **System assigned managed identity**: **Enable**
5. Click **Review + Create** → **Create**
6. Wait for deployment to complete
7. Copy the **Object (principal) ID** under **Account Settings** → **Identity**

---

### Step 2: Import the Required Modules

1. In your Automation Account, navigate to **Shared Resources** → **Modules**
2. Click **+ Add a module** → **Browse from gallery**
3. Import these modules:
   - `ExchangeOnlineManagement`
   - `Microsoft.Graph.Authentication`
4. Wait for both to reach Status: **Available**

**Important**: The modules must be imported for the **same runtime version as the runbook**
(recommend **PowerShell 7.4** if available in your Automation account, otherwise **7.2**).
Module versions must be compatible with that runtime — a module that only supports an older
runtime will fail to load.

---

### Step 3: Grant the Calendars.ReadWrite Graph Application Role

The managed identity needs the Graph **application** role `Calendars.ReadWrite` to read and
delete calendar events in all user mailboxes. Assign it with PowerShell:

```powershell
Connect-MgGraph -Scopes 'AppRoleAssignment.ReadWrite.All','Application.Read.All'

$mi    = Get-MgServicePrincipal -Filter "displayName eq '<AutomationAccountName>'"
$graph = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0000-c000-000000000000'"
$role  = $graph.AppRoles | Where-Object { $_.Value -eq 'Calendars.ReadWrite' -and $_.AllowedMemberTypes -contains 'Application' }

New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $mi.Id -PrincipalId $mi.Id -ResourceId $graph.Id -AppRoleId $role.Id
```

#### Alternative: Scope Access with Exchange RBAC for Applications

Instead of tenant-wide Graph access, you can scope the managed identity to user mailboxes only
via Exchange RBAC for Applications:

```powershell
Connect-ExchangeOnline

New-ServicePrincipal -AppId $mi.AppId -ObjectId $mi.Id -DisplayName 'DepartedUserMeetings'
New-ManagementScope -Name 'UserMailboxes' -RecipientRestrictionFilter "RecipientTypeDetails -eq 'UserMailbox'"
New-ManagementRoleAssignment -App $mi.AppId -Role 'Application Calendars.ReadWrite' -CustomResourceScope 'UserMailboxes'

# VERIFY the access before running the runbook
Test-ServicePrincipalAuthorization -Identity $mi.AppId -Resource <user@domain>
```

**Note**: If you use RBAC for Applications, do **NOT** also assign the `Calendars.ReadWrite`
Graph role above — an Entra role assignment applies tenant-wide regardless of the RBAC scope.
RBAC grants do not appear in the token, so the script only logs a warning if the scope is
missing there. **Verify with `Test-ServicePrincipalAuthorization`.**

---

### Step 4: Grant Exchange Online Access (Mailbox Enumeration)

Scan needs `Get-EXOMailbox` to enumerate user mailboxes. The managed identity needs:

1. The **Office 365 Exchange Online** application role `Exchange.ManageAsApp`
   (appId `00000002-0000-0ff1-ce00-000000000000`), assigned the same way as in Step 3:

   ```powershell
   $exo  = Get-MgServicePrincipal -Filter "appId eq '00000002-0000-0ff1-ce00-000000000000'"
   $role = $exo.AppRoles | Where-Object { $_.Value -eq 'Exchange.ManageAsApp' -and $_.AllowedMemberTypes -contains 'Application' }
   New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $mi.Id -PrincipalId $mi.Id -ResourceId $exo.Id -AppRoleId $role.Id
   ```

2. The Entra role **Exchange Recipient Administrator** (or Exchange Administrator, as in
   `README-ManagedIdentity-Setup.md`), assigned via **Roles and administrators** in Entra
   or with `New-MgDirectoryRoleMemberByRef`.

---

### Step 5: Create the Runbook

1. In your Automation Account, navigate to **Process Automation** → **Runbooks**
2. Click **+ Create a runbook**
3. Configure:
   - **Name**: `Remove-DepartedUserMeetings`
   - **Runbook type**: **PowerShell**
   - **Runtime version**: **7.4** (recommended; otherwise **7.2**)
   - **Description**: `Deletes meetings organized by a departed employee from all user mailboxes`
4. Click **Create**
5. Open the runbook, click **Edit**, paste the entire content of
   `Remove-DepartedUserMeetings.ps1`
6. Click **Save** → **Publish**

---

### Step 6: Test the Runbook (Customer Example)

Parameters are entered when you click **Start** on the runbook. String arrays are entered
as `['a@x.dk','b@x.dk']` and switches as `True`/`False`.

1. **Scan two test mailboxes first:**
   - `Mode` = `Scan`
   - `Organization` = `contoso.onmicrosoft.com`
   - `OrganizerAddress` = `['departed.user@contoso.com','/O=EXCHANGELABS/...']` (include the X500)
   - `OrganizerName` = `Departed User`
   - `Mailbox` = `['user1@contoso.com','user2@contoso.com']`
2. Open the job → **Output** tab and check the `MATCH:` lines and the summary.
3. **Remove dry run** (the test — `-WhatIf` cannot be passed from the portal):
   - `Mode` = `Remove`, `Execute` = `False`, same `Organization`/`OrganizerAddress`/`OrganizerName`
   - Check the `WOULD DELETE:` lines in the Output.
4. **Remove for real:**
   - `Mode` = `Remove`, `Execute` = `True`
   - Check `Deleted:` / `Skipped:` / `Failed:` lines in the Output.
5. **Verify**: run Scan again (optionally without `Mailbox` for all user mailboxes) and
   confirm no more matches are found.

---

## Limits and Behaviour

- **Fair share**: Azure Automation stops cloud jobs after approximately **3 hours**. Large
  tenants should run in batches with the `Mailbox` parameter, or use a **Hybrid Worker**.
- **Graph throttling**: handled automatically with retries on 429/503/504 (honours
  `Retry-After`, max 3 retries).
- **No notices** are sent to attendees; external attendees keep the meeting.
- Deleting a **seriesMaster removes the whole series**, including past occurrences.
- Deletions performed by the managed identity are recorded in the **mailbox audit logs**.

---

## Troubleshooting

### Issue: "403" / AccessDenied on calendar calls

**Solution**: The managed identity is missing `Calendars.ReadWrite` (Step 3) or the
RBAC-for-Applications scope does not cover the mailbox. Verify with
`Test-ServicePrincipalAuthorization -Identity <AppId> -Resource <user@domain>`.

### Issue: "Failed to connect to Exchange Online"

**Solution**: Check that the managed identity has the `Exchange.ManageAsApp` app role AND an
Exchange admin Entra role (Step 4), and that `Organization` is set correctly
(e.g. `contoso.onmicrosoft.com`).

### Issue: Empty Output tab

**Solution**: In Automation the script logs via `Write-Output` (INFO/SUCCESS/ERROR) and
`Write-Warning` (warnings) — everything should appear in the **Output** and **Warnings**
tabs. If Output is completely empty, check the **Errors** tab for an early `throw`
(e.g. a missing required parameter).

### Issue: "Install-Module" / module load errors

**Solution**: The modules must be imported into the Automation account (Step 2) for the
same runtime version as the runbook. The script throws
`Import module <name> into the Automation account (Shared Resources > Modules)` when a
module cannot be loaded.

---

## Quick Reference

### Runbook Parameters

| Parameter | Example | Notes |
|-----------|---------|-------|
| `Mode` | `Scan` / `Remove` | Required |
| `Organization` | `contoso.onmicrosoft.com` | Required (managed identity EXO) |
| `OrganizerAddress` | `['a@x.dk','/O=...']` | SMTP and/or X500 |
| `OrganizerName` | `Departed User` | Optional fallback match |
| `Mailbox` | `['u1@x.dk','u2@x.dk']` | Optional limit |
| `IncludePast` | `False` | `True` includes ended meetings |
| `Execute` | `False` | `True` deletes in Remove mode |

**AuthMethod** defaults to `ManagedIdentity` in Automation. Use `-ManagedIdentityClientId`
only for a user-assigned managed identity.

---

## Support and Resources

- **Script**: `Remove-DepartedUserMeetings.ps1` (same folder)
- **Setup style**: `README-ManagedIdentity-Setup.md` (parent folder)
- **Azure Automation**: [Microsoft Docs](https://learn.microsoft.com/en-us/azure/automation/)
- **Managed Identity**: [Microsoft Docs](https://learn.microsoft.com/en-us/azure/automation/enable-managed-identity-for-automation)
- **RBAC for Applications**: [Microsoft Docs](https://learn.microsoft.com/en-us/exchange/feature-roles)
