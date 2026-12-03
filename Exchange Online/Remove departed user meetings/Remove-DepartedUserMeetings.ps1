<#
    .SYNOPSIS
    Removes meetings organized by a departed employee from all user mailboxes via app-only Microsoft Graph

    .DESCRIPTION
    Script is used to delete meetings organized by a departed employee (whose mailbox is already DELETED)
    from all user mailboxes (RecipientTypeDetails UserMailbox only) using app-only Microsoft Graph
    access (application permission Calendars.ReadWrite, optionally scoped via Exchange RBAC for
    Applications). No permissions are changed on the mailboxes themselves.

    The script runs locally (certificate sign-in, CSV review) AND as an Azure Automation runbook
    (PowerShell 7.x runtime, managed identity). In Automation there is NO CSV: Scan is a report in
    the job Output stream, and Remove finds and deletes the matches directly with the same criteria
    (a dry run unless -Execute is given). -WhatIf cannot be passed from the Automation portal, so the
    dry run (Remove without -Execute) is the test there.

    Local workflow:
    1. Scan     : scans one or two test mailboxes first with -Mailbox. Exports a CSV for review.
    2. Review   : check the CSV and the log; set Delete to 'Yes' on the meetings to remove.
    3. Remove   : dry run without -Execute (with -InputCsv, or without it to scan and delete directly).
    4. Remove   : optionally -Execute -WhatIf to verify the targets.
    5. Remove   : -Execute to actually delete.
    6. Scan     : run a full Scan without -Mailbox afterwards to confirm nothing is left.

    Automation workflow:
    1. Scan   : report in the job Output (MATCH lines + summary). Test with -Mailbox on 1-2 users.
    2. Remove : without -Execute, a dry run lists WOULD DELETE lines in the Output.
    3. Remove : -Execute deletes the matches directly.
    4. Scan   : again to verify nothing is left.

    Parameters are given in the portal when starting the runbook. String arrays like
    -OrganizerAddress are given as ['a@x.dk','b@x.dk'] and switches as True/False.

    By default only meetings that still run into the future are in scope: single meetings that end
    after now, and recurring series with no end date, a numbered range (end cannot be determined
    without expanding, so they are included for review) or an end date of today or later.
    Use -IncludePast to include past meetings as well.

    Prerequisites / setup (local certificate sign-in):
    - An Entra app registration with a certificate (the private key must be in CurrentUser\My
      on the machine that runs the script).
    - Graph application permission Calendars.ReadWrite with admin consent
      (requires Global Administrator or Privileged Role Administrator).
    - Recommended: scope the app with Exchange RBAC for Applications instead of tenant-wide consent:
        New-ServicePrincipal -AppId <AppId> -ObjectId <EnterpriseApp ObjectId> -DisplayName 'DepartedUserMeetings'
        New-ManagementScope -Name 'UserMailboxes' -RecipientRestrictionFilter "RecipientTypeDetails -eq 'UserMailbox'"
        New-ManagementRoleAssignment -App <AppId> -Role 'Application Calendars.ReadWrite' -CustomResourceScope 'UserMailboxes'
        Test-ServicePrincipalAuthorization -Identity <AppId> -Resource <user@domain>
      Note: the Entra consent must then be removed, otherwise it still applies tenant-wide.
    - For -Organization (app-only EXO connection): the Office 365 Exchange Online application
      permission Exchange.ManageAsApp plus the Entra role Exchange Recipient Administrator
      (or Global Reader for read-only mailbox enumeration).
    - For interactive EXO sign-in (no -Organization): an admin with a recipient read role.
    - For Azure Automation with a managed identity: see README-AzureAutomation.md.

    Notices:
    - Attendees' copies may show the deleted organizer as an X500/LegacyExchangeDN address.
      Use -OrganizerName and/or pass X500 addresses with -OrganizerAddress.
    - No notices are sent to attendees, and external attendees keep the meeting.
    - Deleting a seriesMaster removes the whole series, including past occurrences.
    - Deletions performed by the app are recorded in the mailbox audit logs.

    .PARAMETER Mode
    -Mode
        Scan   : scans user calendars for meetings organized by the departed user.
                 Locally: exports a CSV. In Automation: report in the job Output.
        Remove : with -InputCsv (local only), deletes the meetings marked Delete=Yes in the
                 reviewed CSV. Without -InputCsv, scans and deletes the matches directly.

        Required?                    true
        Position?                    0

    .PARAMETER AuthMethod
        Certificate or ManagedIdentity. Default: ManagedIdentity in Azure Automation,
        otherwise Certificate.

    .PARAMETER AppId
        Application (client) ID of the Entra app registration. Required with -AuthMethod Certificate.

    .PARAMETER TenantId
        Tenant ID (GUID) for the Graph connection. Required with -AuthMethod Certificate.

    .PARAMETER CertificateThumbprint
        Thumbprint of the certificate (private key in CurrentUser\My) used for app-only sign-in
        to Graph and, with -Organization, to Exchange Online. Required with -AuthMethod Certificate.

    .PARAMETER ManagedIdentityClientId
        Optional client ID of a user-assigned managed identity (for -AuthMethod ManagedIdentity).

    .PARAMETER Organization
        Optional (e.g. contoso.onmicrosoft.com). When given, Exchange Online connects app-only
        (with the certificate) or with the managed identity. Required with -AuthMethod
        ManagedIdentity whenever Exchange Online is needed (Scan, or Remove without -InputCsv).

    .PARAMETER UserPrincipalName
        Optional UPN for the interactive Exchange Online sign-in.

    .PARAMETER Mailbox
        Optional limit to specific mailboxes (UPN or other identity). Default: all user mailboxes
        (Get-EXOMailbox -RecipientTypeDetails UserMailbox -ResultSize Unlimited).
        In the Automation portal: ['user1@x.dk','user2@x.dk'].

    .PARAMETER OrganizerAddress
        SMTP and/or X500 addresses of the departed organizer. Required for Scan, and for Remove
        when -InputCsv is not given. In the Automation portal: ['a@x.dk','b@x.dk'].

    .PARAMETER OrganizerName
        Optional display name of the departed organizer.

    .PARAMETER IncludePast
        Also include meetings that have already ended. Default: future meetings only.

    .PARAMETER InputCsv
        Path to the reviewed Scan CSV (local only - not supported in Azure Automation).

    .PARAMETER Execute
        Actually delete meetings in Remove mode. Without it, Remove is a dry run only.
        Combine with -WhatIf locally to verify the targets without deleting.

    .PARAMETER OutputPath
        Folder for exported CSV files (local only). Default: the current location.

    .PARAMETER LogPath
        Optional custom path for the log file (local only). Default:
        <OutputPath>\RemoveDepartedUserMeetings_<Mode>_<yyyyMMdd_HHmmss>.log

    .EXAMPLE
    C:\PS> .\Remove-DepartedUserMeetings.ps1 -Mode Scan -AppId $appId -TenantId $tenantId -CertificateThumbprint $thumb -OrganizerAddress 'old.user@domain.com','/O=EXCHANGELABS/...' -OrganizerName 'Old User' -Mailbox 'test1@domain.com','test2@domain.com'
    Scans two test mailboxes for meetings organized by the departed user and exports DepartedUserMeetings_<timestamp>.csv.

    .EXAMPLE
    C:\PS> .\Remove-DepartedUserMeetings.ps1 -Mode Scan -AppId $appId -TenantId $tenantId -CertificateThumbprint $thumb -Organization contoso.onmicrosoft.com -OrganizerAddress 'old.user@domain.com' -IncludePast
    Scans all user mailboxes app-only (EXO via Exchange.ManageAsApp), including past meetings.

    .EXAMPLE
    C:\PS> .\Remove-DepartedUserMeetings.ps1 -Mode Remove -AppId $appId -TenantId $tenantId -CertificateThumbprint $thumb -InputCsv .\DepartedUserMeetings_20261201_120000.csv
    Dry run: logs WOULD DELETE for every row marked Delete=Yes.

    .EXAMPLE
    C:\PS> .\Remove-DepartedUserMeetings.ps1 -Mode Remove -AppId $appId -TenantId $tenantId -CertificateThumbprint $thumb -InputCsv .\DepartedUserMeetings_20261201_120000.csv -Execute -WhatIf
    Shows what would be deleted (Result WhatIf) without deleting anything.

    .EXAMPLE
    C:\PS> .\Remove-DepartedUserMeetings.ps1 -Mode Remove -AppId $appId -TenantId $tenantId -CertificateThumbprint $thumb -InputCsv .\DepartedUserMeetings_20261201_120000.csv -Execute
    Deletes the meetings marked Delete=Yes and exports RemoveResult_<timestamp>.csv.

    .EXAMPLE
    Runbook in Azure Automation (managed identity), Scan on two test mailboxes:
    Mode='Scan', Organization='contoso.onmicrosoft.com',
    OrganizerAddress=['old.user@domain.com'], OrganizerName='Old User', Mailbox=['user1@domain.com']
    The report is shown in the job Output.

    .EXAMPLE
    Runbook in Azure Automation (managed identity), Remove dry run:
    Mode='Remove', Organization='contoso.onmicrosoft.com',
    OrganizerAddress=['old.user@domain.com'], OrganizerName='Old User', Execute=False
    Lists WOULD DELETE lines in the job Output without deleting.

    .EXAMPLE
    Runbook in Azure Automation (managed identity), Remove:
    Mode='Remove', Organization='contoso.onmicrosoft.com',
    OrganizerAddress=['old.user@domain.com'], OrganizerName='Old User', Execute=True
    Finds and deletes the matching meetings directly.

    .COPYRIGHT
    MIT License, feel free to distribute and use as you like, please leave author information.

    .LINK
    BLOG: http://www.hcandersen.net
    X: @dk_hcandersen

    .DISCLAIMER
    This script is provided AS-IS, with no warranty - Use at own risk.
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory=$true)]
    [ValidateSet('Scan','Remove')]
    [string]$Mode,

    [Parameter(Mandatory=$false)]
    [ValidateSet('Certificate','ManagedIdentity')]
    [string]$AuthMethod,

    [Parameter(Mandatory=$false)]
    [string]$AppId,

    [Parameter(Mandatory=$false)]
    [string]$TenantId,

    [Parameter(Mandatory=$false)]
    [string]$CertificateThumbprint,

    [Parameter(Mandatory=$false)]
    [string]$ManagedIdentityClientId,

    [Parameter(Mandatory=$false)]
    [string]$Organization,

    [Parameter(Mandatory=$false)]
    [string]$UserPrincipalName,

    [Parameter(Mandatory=$false)]
    [string[]]$Mailbox,

    [Parameter(Mandatory=$false)]
    [string[]]$OrganizerAddress,

    [Parameter(Mandatory=$false)]
    [string]$OrganizerName,

    [Parameter(Mandatory=$false)]
    [switch]$IncludePast,

    [Parameter(Mandatory=$false)]
    [string]$InputCsv,

    [Parameter(Mandatory=$false)]
    [switch]$Execute,

    [Parameter(Mandatory=$false)]
    [string]$OutputPath = (Get-Location).Path,

    [Parameter(Mandatory=$false)]
    [string]$LogPath
)

$ErrorActionPreference = "Continue"
$script:IsAutomation = [bool]$env:AUTOMATION_ASSET_ACCOUNTID -or [bool]($PSPrivateMetadata -and $PSPrivateMetadata.JobId)
if (-not $AuthMethod) {
    $AuthMethod = if ($script:IsAutomation) { 'ManagedIdentity' } else { 'Certificate' }
}
$needExo = ($Mode -eq 'Scan') -or ($Mode -eq 'Remove' -and -not $InputCsv)

$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
if (-not $LogPath) {
    $LogPath = Join-Path -Path $OutputPath -ChildPath "RemoveDepartedUserMeetings_${Mode}_$timestamp.log"
}
$base = 'https://graph.microsoft.com/v1.0'
$script:ClientSideFilter = $false
$graphHeaders = @{ Prefer = 'outlook.timezone="UTC", IdType="ImmutableId"' }
$script:csvEncoding = if ($PSVersionTable.PSVersion.Major -ge 7) { 'utf8BOM' } else { 'UTF8' }

# Validate mode/auth-specific required parameters
if ($script:IsAutomation -and $InputCsv) {
    throw "-InputCsv is not supported in Azure Automation; run Remove without -InputCsv"
}
if ($AuthMethod -eq 'Certificate' -and (-not $AppId -or -not $TenantId -or -not $CertificateThumbprint)) {
    throw "-AppId, -TenantId and -CertificateThumbprint are required with -AuthMethod Certificate"
}
if ($AuthMethod -eq 'ManagedIdentity' -and $needExo -and -not $Organization) {
    throw "-Organization is required with -AuthMethod ManagedIdentity (needed for the Exchange Online connection)"
}
if ($needExo -and -not $OrganizerAddress) {
    throw "-OrganizerAddress is required for -Mode Scan, and for -Mode Remove when -InputCsv is not given"
}

# Function to write to log (log file + console locally, Output/Warning streams in Automation)
function Write-Log {
    param(
        [string]$Message,
        [ValidateSet('INFO','SUCCESS','WARNING','ERROR')]
        [string]$Level = 'INFO'
    )

    if ($script:IsAutomation) {
        # Write-Output goes to the job Output stream; WARNING to the Warnings stream.
        # Do not use Write-Error: per-item errors must not fail the job.
        switch ($Level) {
            'WARNING' { Write-Warning $Message }
            'ERROR'   { Write-Output "[ERROR] $Message" }
            default   { Write-Output "[$Level] $Message" }
        }
        return
    }

    $logTimestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logMessage = "[$logTimestamp] [$Level] $Message"

    Add-Content -Path $LogPath -Value $logMessage -WhatIf:$false

    switch ($Level) {
        'SUCCESS' { Write-Host $logMessage -ForegroundColor Green }
        'WARNING' { Write-Host $logMessage -ForegroundColor Yellow }
        'ERROR'   { Write-Host $logMessage -ForegroundColor Red }
        default   { Write-Host $logMessage -ForegroundColor White }
    }
}

# Function to check and install a required module (local only)
function Install-RequiredModule {
    param([string]$Name)

    Write-Log "Checking for module $Name..." -Level INFO
    $module = Get-Module -ListAvailable -Name $Name | Sort-Object Version -Descending | Select-Object -First 1

    if (-not $module) {
        Write-Log "Module $Name not found. Installing for current user..." -Level WARNING
        try {
            Install-Module -Name $Name -Force -AllowClobber -Scope CurrentUser -ErrorAction Stop
            Write-Log "Module $Name installed successfully" -Level SUCCESS
        }
        catch {
            Write-Log "Failed to install module ${Name}: $($_.Exception.Message)" -Level ERROR
            throw "Module installation failed. Please install manually: Install-Module -Name $Name -Scope CurrentUser"
        }
    }
    else {
        Write-Log "Module $Name found (Version: $($module.Version))" -Level SUCCESS
    }
}

# Function to make a required module available (Import in Automation, install locally)
function Import-RequiredModule {
    param([string]$Name)

    if ($script:IsAutomation) {
        try {
            Import-Module $Name -ErrorAction Stop
        }
        catch {
            throw "Import module $Name into the Automation account (Shared Resources > Modules)"
        }
        Write-Log "Module $Name imported" -Level SUCCESS
    }
    else {
        Install-RequiredModule -Name $Name
    }
}

# Function to connect to Exchange Online (reuse existing session if possible)
function Connect-ExchangeOnlineService {
    Write-Log "Checking Exchange Online connection..." -Level INFO

    $connected = $null
    try {
        $connected = Get-ConnectionInformation -ErrorAction SilentlyContinue | Where-Object { $_.State -eq 'Connected' } | Select-Object -First 1
    }
    catch { $connected = $null }
    if ($connected) {
        Write-Log "Already connected to Exchange Online" -Level SUCCESS
        return
    }

    try {
        Write-Log "Not connected to Exchange Online. Connecting..." -Level INFO
        if ($AuthMethod -eq 'ManagedIdentity') {
            $exoArgs = @{ ManagedIdentity = $true; Organization = $Organization; ShowBanner = $false; ErrorAction = 'Stop' }
            if ($ManagedIdentityClientId) { $exoArgs['ManagedIdentityAccountId'] = $ManagedIdentityClientId }
            Connect-ExchangeOnline @exoArgs
        }
        elseif ($Organization) {
            Connect-ExchangeOnline -AppId $AppId -CertificateThumbprint $CertificateThumbprint -Organization $Organization -ShowBanner:$false -ErrorAction Stop
        }
        elseif ($UserPrincipalName) {
            Connect-ExchangeOnline -ShowBanner:$false -UserPrincipalName $UserPrincipalName -ErrorAction Stop
        }
        else {
            Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
        }
        Write-Log "Successfully connected to Exchange Online" -Level SUCCESS
    }
    catch {
        Write-Log "Failed to connect to Exchange Online: $($_.Exception.Message)" -Level ERROR
        throw "Exchange Online connection failed. Please check your auth method and try again."
    }
}

# Function to connect to Microsoft Graph (app-only or managed identity)
function Connect-GraphService {
    Write-Log "Checking Microsoft Graph connection..." -Level INFO

    $ctx = $null
    if ($AuthMethod -eq 'ManagedIdentity') {
        try {
            $graphArgs = @{ Identity = $true; NoWelcome = $true; ErrorAction = 'Stop' }
            if ($ManagedIdentityClientId) { $graphArgs['ClientId'] = $ManagedIdentityClientId }
            Connect-MgGraph @graphArgs
            Write-Log "Successfully connected to Microsoft Graph with managed identity" -Level SUCCESS
            $ctx = Get-MgContext
        }
        catch {
            Write-Log "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -Level ERROR
            throw "Microsoft Graph connection failed. Check the managed identity configuration."
        }
    }
    else {
        $ctx = Get-MgContext -ErrorAction SilentlyContinue
        if ($ctx -and $ctx.AuthType -eq 'AppOnly' -and $ctx.ClientId -eq $AppId) {
            Write-Log "Already connected to Microsoft Graph app-only (ClientId $AppId)" -Level SUCCESS
        }
        else {
            try {
                Connect-MgGraph -ClientId $AppId -TenantId $TenantId -CertificateThumbprint $CertificateThumbprint -NoWelcome -ErrorAction Stop
                Write-Log "Successfully connected to Microsoft Graph app-only (ClientId $AppId)" -Level SUCCESS
                $ctx = Get-MgContext
            }
            catch {
                Write-Log "Failed to connect to Microsoft Graph: $($_.Exception.Message)" -Level ERROR
                throw "Microsoft Graph connection failed. Check AppId, TenantId and CertificateThumbprint."
            }
        }
    }

    if (-not ($ctx -and ($ctx.Scopes -contains 'Calendars.ReadWrite'))) {
        Write-Log "Calendars.ReadWrite application permission not found in token - OK if access is granted via Exchange RBAC for Applications, otherwise grant it and admin consent" -Level WARNING
    }
}

# Function to extract the HTTP status code from a Graph error (works in PS 5.1 and 7)
function Get-GraphStatusCode {
    param([System.Management.Automation.ErrorRecord]$ErrorRecord)

    try {
        $response = $ErrorRecord.Exception.Response
        if ($response -and $response.StatusCode) {
            return [int]$response.StatusCode
        }
    }
    catch { $null = $_ }

    $message = $ErrorRecord.Exception.Message
    if ($message -match '\b(4\d\d|5\d\d)\b') {
        return [int]$Matches[1]
    }
    switch -Regex ($message) {
        'TooManyRequests' { return 429 }
        'Forbidden'       { return 403 }
        'NotFound'        { return 404 }
        'Unauthorized'    { return 401 }
        'BadRequest'      { return 400 }
    }
    return $null
}

# Function to call Microsoft Graph with retry on 429/503/504
# NOTE: only WARNING logs here - this function returns a value, and Write-Output would pollute it in Automation
function Invoke-GraphRequestWithRetry {
    param(
        [string]$Method,
        [string]$Uri
    )

    $maxRetries = 3
    for ($attempt = 1; $attempt -le ($maxRetries + 1); $attempt++) {
        try {
            return Invoke-MgGraphRequest -Method $Method -Uri $Uri -Headers $graphHeaders -OutputType PSObject -ErrorAction Stop
        }
        catch {
            $statusCode = Get-GraphStatusCode -ErrorRecord $_
            if (($statusCode -in 429,503,504) -and $attempt -le $maxRetries) {
                $waitSeconds = 10 * $attempt
                $retryAfter = $null
                try { $retryAfter = $_.Exception.Response.Headers.GetValues('Retry-After') | Select-Object -First 1 } catch { $null = $_ }
                if (-not $retryAfter) { try { $retryAfter = $_.Exception.Response.Headers['Retry-After'] } catch { $null = $_ } }
                if ($retryAfter) { $waitSeconds = [int]$retryAfter }
                Write-Log "Graph request throttled/failed with $statusCode. Retry $attempt of $maxRetries in $waitSeconds seconds..." -Level WARNING
                Start-Sleep -Seconds $waitSeconds
            }
            else {
                throw
            }
        }
    }
}

# Function to format a UTC dateTime string as "yyyy-MM-dd HH:mm UTC (yyyy-MM-dd HH:mm local)"
function Format-MeetingTime {
    param([string]$utc)

    if ([string]::IsNullOrWhiteSpace($utc)) { return '' }
    try {
        $dt = [datetime]::SpecifyKind([datetime]::Parse($utc, [Globalization.CultureInfo]::InvariantCulture), 'Utc')
        $local = $dt.ToLocalTime()
        return "$($dt.ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture)) UTC ($($local.ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture)) local)"
    }
    catch {
        return $utc
    }
}

# Function to get the list of user mailboxes to process
# NOTE: only WARNING logs here - this function returns a value, and Write-Output would pollute it in Automation
function Get-TargetMailbox {
    if ($Mailbox) {
        $list = @()
        foreach ($identity in $Mailbox) {
            try {
                $mbx = Get-EXOMailbox -Identity $identity -Properties ExternalDirectoryObjectId,UserPrincipalName,PrimarySmtpAddress -ErrorAction Stop
                if ($mbx.RecipientTypeDetails -ne 'UserMailbox') {
                    Write-Log "Skipping '$identity': RecipientTypeDetails is '$($mbx.RecipientTypeDetails)', not UserMailbox" -Level WARNING
                    continue
                }
                $list += $mbx
            }
            catch {
                Write-Log "Could not resolve mailbox '$identity': $($_.Exception.Message)" -Level WARNING
            }
        }
        return $list
    }
    return @(Get-EXOMailbox -RecipientTypeDetails UserMailbox -ResultSize Unlimited -Properties ExternalDirectoryObjectId,UserPrincipalName,PrimarySmtpAddress)
}

# Start logging
Write-Log "========================================" -Level INFO
Write-Log "Remove Departed User Meetings Script Started" -Level INFO
Write-Log "========================================" -Level INFO
Write-Log "Mode: $Mode" -Level INFO
Write-Log "AuthMethod: $AuthMethod" -Level INFO
if ($script:IsAutomation) { Write-Log "Running in Azure Automation - output goes to the job Output stream, no CSV/log files" -Level INFO }
else { Write-Log "Log File: $LogPath" -Level INFO }
Write-Log "========================================" -Level INFO

# Install/import required modules (EXO only needed for mailbox enumeration)
if ($needExo) {
    Import-RequiredModule -Name 'ExchangeOnlineManagement'
}
Import-RequiredModule -Name 'Microsoft.Graph.Authentication'

# Connect to Exchange Online and Microsoft Graph
if ($needExo) {
    Connect-ExchangeOnlineService
}
Connect-GraphService

# ================= SCAN (Mode Scan, or Remove without -InputCsv) =================
$meetingRows = @()
$failedRows = @()
if ($needExo) {
    $addrSet = @{}
    foreach ($a in $OrganizerAddress) {
        $addrSet[$a.Trim().ToLower()] = $true
    }

    # Build the server-side filter
    $escName = $null
    $filterParts = @()
    foreach ($a in $OrganizerAddress) {
        $esc = $a.Trim() -replace "'", "''"
        $filterParts += "organizer/emailAddress/address eq '$esc'"
    }
    if ($OrganizerName) {
        $escName = $OrganizerName -replace "'", "''"
        $filterParts += "organizer/emailAddress/name eq '$escName'"
    }
    $encFilter = [uri]::EscapeDataString($filterParts -join ' or ')
    $select = 'id,iCalUId,subject,organizer,type,start,end,recurrence,isOrganizer'

    $nowUtc = (Get-Date).ToUniversalTime()
    Write-Log "Date filter: $(if ($IncludePast) { 'none (-IncludePast)' } else { "future only (ending after $($nowUtc.ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture)) UTC)" })" -Level INFO
    $mailboxes = @(Get-TargetMailbox)
    Write-Log "Scanning $($mailboxes.Count) mailbox calendar(s) for meetings organized by: $($OrganizerAddress -join ', ')" -Level INFO

    $scanned = 0
    foreach ($mbx in $mailboxes) {
        $userId = if ($mbx.ExternalDirectoryObjectId) { $mbx.ExternalDirectoryObjectId } else { $mbx.PrimarySmtpAddress }
        Write-Log "Scanning $($mbx.UserPrincipalName)..." -Level INFO

        $uri = "$base/users/$userId/calendar/events?`$filter=$encFilter&`$select=$select&`$top=100"
        if ($script:ClientSideFilter) {
            $uri = "$base/users/$userId/calendar/events?`$select=$select&`$top=100"
        }

        $firstPage = $true
        $events = @()
        try {
            while ($uri) {
                try {
                    $response = Invoke-GraphRequestWithRetry -Method GET -Uri $uri
                }
                catch {
                    $statusCode = Get-GraphStatusCode -ErrorRecord $_
                    if ($statusCode -eq 400 -and $firstPage -and -not $script:ClientSideFilter) {
                        Write-Log "Server-side filter rejected (400). Falling back to client-side filtering for all mailboxes." -Level WARNING
                        $script:ClientSideFilter = $true
                        $uri = "$base/users/$userId/calendar/events?`$select=$select&`$top=100"
                        continue
                    }
                    throw
                }
                $firstPage = $false
                if ($response.value) { $events += $response.value }
                $uri = $response.'@odata.nextLink'
            }
        }
        catch {
            $statusCode = Get-GraphStatusCode -ErrorRecord $_
            $reason = "Error $statusCode - $($_.Exception.Message)"
            if ($statusCode -in 401,403) { $reason = "AccessDenied ($statusCode)" }
            elseif ($statusCode -eq 404) { $reason = "Failed (404) - mailbox/calendar not found" }
            $failedRows += [PSCustomObject]@{ MailboxUPN = $mbx.UserPrincipalName; Reason = $reason }
            Write-Log "$($mbx.UserPrincipalName): $reason" -Level ERROR
            continue
        }
        $scanned++

        # Client-side match (always applied, also to server-filtered results)
        foreach ($ev in $events) {
            if ($ev.isOrganizer -eq $true) { continue }
            if ($ev.type -eq 'occurrence') { continue }

            $orgAddr = $ev.organizer.emailAddress.address
            $orgName = $ev.organizer.emailAddress.name
            $match = $false
            if ($orgAddr -and $addrSet.ContainsKey($orgAddr.Trim().ToLower())) { $match = $true }
            if (-not $match -and $OrganizerName -and $orgName -and ($orgName -ieq $OrganizerName)) { $match = $true }
            if (-not $match) { continue }

            # Future filter: skip meetings that have already ended (unless -IncludePast)
            $range = if ($ev.type -eq 'seriesMaster' -and $ev.recurrence) { $ev.recurrence.range } else { $null }
            if (-not $IncludePast) {
                if ($ev.type -eq 'seriesMaster') {
                    if ($range -and $range.type -eq 'endDate' -and $range.endDate -and ([datetime]$range.endDate -lt $nowUtc.Date)) { continue }
                }
                elseif ($ev.end.dateTime -and ([datetime]$ev.end.dateTime -lt $nowUtc)) { continue }
            }

            $recurrenceEnd = ''
            if ($range) {
                $recurrenceEnd = switch ($range.type) {
                    'noEnd'    { 'NoEnd' }
                    'numbered' { "After $($range.numberOfOccurrences) occurrences" }
                    default    { $range.endDate }
                }
            }

            $startLocal = ''
            $endLocal = ''
            try { if ($ev.start.dateTime) { $startLocal = [datetime]::SpecifyKind([datetime]::Parse($ev.start.dateTime, [Globalization.CultureInfo]::InvariantCulture), 'Utc').ToLocalTime().ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) } } catch { $startLocal = '' }
            try { if ($ev.end.dateTime)   { $endLocal   = [datetime]::SpecifyKind([datetime]::Parse($ev.end.dateTime,   [Globalization.CultureInfo]::InvariantCulture), 'Utc').ToLocalTime().ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) } } catch { $endLocal = '' }

            $matchLine = "MATCH: $($mbx.UserPrincipalName) | '$($ev.subject)' | Start $(Format-MeetingTime $ev.start.dateTime) | End $(Format-MeetingTime $ev.end.dateTime) | $($ev.type)"
            if ($recurrenceEnd) { $matchLine += " | Series end: $recurrenceEnd" }
            Write-Log $matchLine -Level INFO

            $meetingRows += [PSCustomObject]@{
                Delete        = 'Yes'
                MailboxUPN    = $mbx.UserPrincipalName
                Subject       = $ev.subject
                Organizer     = $orgAddr
                OrganizerName = $orgName
                Type          = $ev.type
                StartUtc      = $ev.start.dateTime
                EndUtc        = $ev.end.dateTime
                StartLocal    = $startLocal
                EndLocal      = $endLocal
                RecurrenceEnd = $recurrenceEnd
                iCalUId       = $ev.iCalUId
                EventId       = $ev.id
                UserId        = $userId
            }
        }
        Write-Log "$($mbx.UserPrincipalName): $($events.Count) event(s) read, $(@($meetingRows | Where-Object MailboxUPN -eq $mbx.UserPrincipalName).Count) match(es) so far" -Level INFO
    }

    if ($Mode -eq 'Scan') {
        if (-not $script:IsAutomation) {
            $scanCsvPath = Join-Path -Path $OutputPath -ChildPath "DepartedUserMeetings_$timestamp.csv"
            $meetingRows | Export-Csv -Path $scanCsvPath -Delimiter ';' -Encoding $script:csvEncoding -NoTypeInformation -WhatIf:$false
            Write-Log "Meetings exported to: $scanCsvPath" -Level SUCCESS
            Write-Log "Review the CSV in Excel and set Delete=Yes only for the meetings to remove. Then run -Mode Remove -InputCsv '$scanCsvPath'." -Level INFO
        }

        if ($failedRows.Count -gt 0) {
            if ($script:IsAutomation) {
                foreach ($f in $failedRows) {
                    Write-Log "FAILED MAILBOX: $($f.MailboxUPN) - $($f.Reason)" -Level ERROR
                }
            }
            else {
                $failedCsvPath = Join-Path -Path $OutputPath -ChildPath "ScanFailedMailboxes_$timestamp.csv"
                $failedRows | Export-Csv -Path $failedCsvPath -Delimiter ';' -Encoding $script:csvEncoding -NoTypeInformation -WhatIf:$false
                Write-Log "Failed/denied mailboxes exported to: $failedCsvPath" -Level WARNING
                Write-Log "Rerun them with: -Mode Scan -Mailbox '<upn1>','<upn2>',... (same -OrganizerAddress/-OrganizerName)" -Level WARNING
            }
        }

        Write-Log "========================================" -Level INFO
        Write-Log "SUMMARY" -Level INFO
        Write-Log "Mailboxes scanned: $scanned" -Level SUCCESS
        Write-Log "Meetings found: $($meetingRows.Count)" -Level SUCCESS
        Write-Log "Failed/denied mailboxes: $($failedRows.Count)" -Level ERROR
        if (-not $script:IsAutomation) { Write-Log "Meetings CSV: $scanCsvPath" -Level INFO }
        Write-Log "========================================" -Level INFO
    }
}

# ================= MODE: Remove =================
if ($Mode -eq 'Remove') {
    $modeBanner = if (-not $Execute) { 'MODE: Remove - DRY RUN (no -Execute)' }
                  elseif ($WhatIfPreference) { 'MODE: Remove - WHATIF (-Execute -WhatIf, nothing will be deleted)' }
                  else { 'MODE: Remove - EXECUTE - meetings WILL be deleted' }
    Write-Log $modeBanner -Level WARNING

    $rows = @()
    if ($InputCsv) {
        $rows = @(Import-Csv -Path $InputCsv -Delimiter ';')
        foreach ($col in 'UserId','EventId','Delete') {
            if (-not $rows -or -not ($rows[0].PSObject.Properties.Name -contains $col)) {
                throw "Input CSV is missing required column '$col'"
            }
        }
    }
    else {
        $rows = @($meetingRows)
    }

    $toDelete = @($rows | Where-Object { $_.Delete -match '^(Yes|Ja|Y|J)$' })
    $source = if ($InputCsv) { $InputCsv } else { "the scan above" }
    Write-Log "$($toDelete.Count) of $($rows.Count) row(s) marked for deletion from $source" -Level INFO

    $resultRows = @()
    foreach ($row in $rows) {
        $out = $row.PSObject.Copy()
        $out | Add-Member -NotePropertyName Result -NotePropertyValue '' -Force
        $out | Add-Member -NotePropertyName Error -NotePropertyValue '' -Force

        if ($row.Delete -notmatch '^(Yes|Ja|Y|J)$') {
            $out.Result = 'Skipped'
            $out.Error = 'Delete flag not set'
            $resultRows += $out
            continue
        }

        $desc = "$($row.MailboxUPN) | '$($row.Subject)' | Start $(Format-MeetingTime $row.StartUtc) | $($row.Type)"
        if ($row.RecurrenceEnd) { $desc += " | Series end: $($row.RecurrenceEnd)" }

        $uri = "$base/users/$($row.UserId)/events/$([uri]::EscapeDataString($row.EventId))"
        if (-not $Execute) {
            Write-Log "WOULD DELETE: $desc" -Level INFO
            $out.Result = 'DryRun'
            $resultRows += $out
            continue
        }

        if ($PSCmdlet.ShouldProcess($desc, "DELETE $uri")) {
            try {
                $null = Invoke-GraphRequestWithRetry -Method DELETE -Uri $uri
                $out.Result = 'Deleted'
                Write-Log "Deleted: $desc" -Level SUCCESS
            }
            catch {
                $statusCode = Get-GraphStatusCode -ErrorRecord $_
                if ($statusCode -eq 404) {
                    $out.Result = 'Skipped'
                    $out.Error = 'Not found (already deleted)'
                    Write-Log "Skipped (not found): $desc" -Level WARNING
                }
                else {
                    $out.Result = 'Failed'
                    $out.Error = $_.Exception.Message
                    Write-Log "FAILED: $desc - $($_.Exception.Message)" -Level ERROR
                }
            }
        }
        else {
            $out.Result = 'WhatIf'
            Write-Log "WhatIf: $desc" -Level INFO
        }
        $resultRows += $out
    }

    if (-not $script:IsAutomation) {
        $removeCsvPath = Join-Path -Path $OutputPath -ChildPath "RemoveResult_$timestamp.csv"
        $resultRows | Export-Csv -Path $removeCsvPath -Delimiter ';' -Encoding $script:csvEncoding -NoTypeInformation -WhatIf:$false
        Write-Log "Results exported to: $removeCsvPath" -Level SUCCESS
    }

    Write-Log "========================================" -Level INFO
    Write-Log "SUMMARY" -Level INFO
    Write-Log "Rows processed: $($rows.Count)" -Level INFO
    Write-Log "Marked for deletion: $(@($toDelete).Count)" -Level INFO
    Write-Log "Deleted: $(@($resultRows | Where-Object Result -eq 'Deleted').Count)" -Level SUCCESS
    Write-Log "DryRun: $(@($resultRows | Where-Object Result -eq 'DryRun').Count)" -Level INFO
    Write-Log "WhatIf: $(@($resultRows | Where-Object Result -eq 'WhatIf').Count)" -Level INFO
    Write-Log "Skipped: $(@($resultRows | Where-Object Result -eq 'Skipped').Count)" -Level WARNING
    Write-Log "Failed: $(@($resultRows | Where-Object Result -eq 'Failed').Count)" -Level ERROR
    if (-not $script:IsAutomation) { Write-Log "Result CSV: $removeCsvPath" -Level INFO }
    Write-Log "========================================" -Level INFO
}

if ($script:IsAutomation) { Write-Log "Script completed." -Level INFO }
else { Write-Log "Script completed. Log file: $LogPath" -Level INFO }
