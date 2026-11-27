<#
REQUIRES:
- ExchangeOnlineManagement (v3+)
- Windows PowerShell 5.1 or PowerShell 7 (Windows, with a desktop session)

WHAT IT DOES:
- Opens a WPF GUI where you type a user's UPN.
- Connects to Exchange Online (interactive sign-in).
- Reports the shared mailboxes the user has Full Access to (Direct / Via group / Nested),
  the distribution lists (incl. mail-enabled security groups) the user belongs to,
  and the Microsoft 365 groups the user belongs to.
- Nested/transitive group membership is resolved client-side.
- Uses classic Exchange cmdlets only (Get-Mailbox, Get-Recipient, Get-DistributionGroup(Member),
  Get-UnifiedGroup(Links), Get-MailboxPermission) - the Get-EXO* REST cmdlets are not used.
- Exports all results to CSV.

OUTPUT:
- Interactive GUI with three tabs + "Export CSV" button.
- Log file written to %TEMP%\UserExchangeMembership\UserMembership_<yyyyMMdd_HHmmss>.log
#>

$ErrorActionPreference = 'Stop'

# Force TLS 1.2 on Windows PowerShell (process-wide, also covers the worker runspace)
if ($PSVersionTable.PSEdition -eq 'Desktop') {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
}

# Load GUI assemblies
Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Windows.Forms

# Prerequisite check (early, graceful)
if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    [System.Windows.MessageBox]::Show(
        'ExchangeOnlineManagement module is not installed.' + [Environment]::NewLine +
        'Install it with: Install-Module ExchangeOnlineManagement -Scope CurrentUser',
        'Prerequisite missing')
    exit 1
}

#region XAML
[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Exchange Online - User Membership" Height="640" Width="1080"
        WindowStartupLocation="CenterScreen">
  <Grid Margin="12">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
      <RowDefinition Height="170"/>
      <RowDefinition Height="Auto"/>
    </Grid.RowDefinitions>

    <DockPanel Grid.Row="0" Margin="0,0,0,10" LastChildFill="False">
      <TextBlock Text="User UPN:" VerticalAlignment="Center" Margin="0,0,8,0" FontWeight="Bold"/>
      <TextBox x:Name="txtUPN" Width="300" Padding="4" VerticalContentAlignment="Center"/>
      <Button x:Name="btnSearch" Content="Search" Width="80" Margin="8,0,0,0" Padding="4"/>
      <Button x:Name="btnRefresh" Content="Refresh index" Width="100" Margin="8,0,0,0" Padding="4"/>
      <Button x:Name="btnExport" Content="Export CSV" Width="90" Margin="8,0,0,0" Padding="4"/>
      <Button x:Name="btnConnect" Content="Connect" Width="80" Margin="8,0,0,0" Padding="4"/>
      <Button x:Name="btnDisconnect" Content="Disconnect" Width="90" Margin="8,0,0,0" Padding="4"/>
    </DockPanel>

    <Grid Grid.Row="1" Margin="0,0,0,10">
      <Grid.ColumnDefinitions>
        <ColumnDefinition Width="*"/>
        <ColumnDefinition Width="Auto"/>
      </Grid.ColumnDefinitions>
      <TextBlock x:Name="txtStatus" Grid.Column="0" Text="Idle - enter a UPN and click Search."
                 VerticalAlignment="Center" TextWrapping="Wrap" Foreground="#444444"/>
      <ProgressBar x:Name="progBar" Grid.Column="1" Width="220" Height="18" Minimum="0" Maximum="100"
                   Margin="10,0,0,0" VerticalAlignment="Center"/>
    </Grid>

    <TabControl Grid.Row="2">
      <TabItem Header="Shared Mailboxes">
        <DataGrid x:Name="dgShared" AutoGenerateColumns="True" IsReadOnly="True"
                  CanUserAddRows="False" HeadersVisibility="Column" Margin="4"/>
      </TabItem>
      <TabItem Header="Distribution Lists">
        <DataGrid x:Name="dgDL" AutoGenerateColumns="True" IsReadOnly="True"
                  CanUserAddRows="False" HeadersVisibility="Column" Margin="4"/>
      </TabItem>
      <TabItem Header="Microsoft 365 Groups">
        <DataGrid x:Name="dgM365" AutoGenerateColumns="True" IsReadOnly="True"
                  CanUserAddRows="False" HeadersVisibility="Column" Margin="4"/>
      </TabItem>
    </TabControl>

    <GroupBox Grid.Row="3" Header="Log" Margin="0,10,0,0">
      <TextBox x:Name="txtLog" IsReadOnly="True" TextWrapping="NoWrap"
               VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"
               FontFamily="Consolas" FontSize="12"/>
    </GroupBox>

    <StackPanel Grid.Row="4" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,10,0,0">
      <Button x:Name="btnClose" Content="Close" Width="90" Padding="4"/>
    </StackPanel>
  </Grid>
</Window>
'@

$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [Windows.Markup.XamlReader]::Load($reader)
$reader.Close()

$txtUPN      = $window.FindName('txtUPN')
$txtStatus   = $window.FindName('txtStatus')
$progBar     = $window.FindName('progBar')
$btnSearch   = $window.FindName('btnSearch')
$btnRefresh  = $window.FindName('btnRefresh')
$btnExport   = $window.FindName('btnExport')
$btnConnect  = $window.FindName('btnConnect')
$btnDisconnect = $window.FindName('btnDisconnect')
$btnClose    = $window.FindName('btnClose')
$dgShared    = $window.FindName('dgShared')
$dgDL        = $window.FindName('dgDL')
$dgM365      = $window.FindName('dgM365')
$txtLog      = $window.FindName('txtLog')
#endregion

#region Functions (UI thread)
$logDir  = Join-Path $env:TEMP 'UserExchangeMembership'
if (-not (Test-Path $logDir)) { New-Item -ItemType Directory -Path $logDir -Force | Out-Null }
$logFile = Join-Path $logDir ("UserMembership_" + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.log')

function Add-Log([string]$msg) {
    $line = '[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $msg
    if ($syncHash -and $syncHash.LogQueue) { $syncHash.LogQueue.Enqueue($line) }
    else { Write-Host $line }
}

function Start-Search {
    $upn = $txtUPN.Text.Trim()
    if (-not $upn) {
        [System.Windows.MessageBox]::Show($window, 'Please enter a user UPN.', 'Info') | Out-Null
        return
    }
    Add-Log "Search requested for UPN: $upn"
    $syncHash.UPN       = $upn
    $syncHash.Completed = $false
    $syncHash.Error     = $null
    $syncHash.Results   = $null
    $syncHash.Status    = 'Starting...'
    $syncHash.Progress  = 0
    $syncHash.Mode      = 'Search'
    $syncHash.Run       = $true

    $btnSearch.IsEnabled  = $false
    $btnRefresh.IsEnabled = $false
    $btnConnect.IsEnabled = $false
    $btnDisconnect.IsEnabled = $false
    $progBar.IsIndeterminate = $true
    if (-not $timer.IsEnabled) { $timer.Start() }
}

function Update-ConnectionButtons {
    if ($syncHash.Connected) {
        $btnConnect.IsEnabled    = $false
        $btnDisconnect.IsEnabled = $true
    }
    else {
        $btnConnect.IsEnabled    = $true
        $btnDisconnect.IsEnabled = $false
    }
}

function Request-Connect {
    Add-Log 'Connect requested.'
    $syncHash.Completed    = $false
    $syncHash.Error        = $null
    $syncHash.Progress     = 0
    $syncHash.Status       = 'Connecting to Exchange Online...'
    $syncHash.Mode         = 'Connect'
    $syncHash.ConnectReq   = $true
    $btnConnect.IsEnabled    = $false
    $btnDisconnect.IsEnabled = $false
    $progBar.IsIndeterminate = $true
    if (-not $timer.IsEnabled) { $timer.Start() }
}

function Request-Disconnect {
    Add-Log 'Disconnect requested.'
    $syncHash.Completed    = $false
    $syncHash.Error        = $null
    $syncHash.Progress     = 0
    $syncHash.Status       = 'Disconnecting from Exchange Online...'
    $syncHash.Mode         = 'Disconnect'
    $syncHash.DisconnectReq = $true
    $btnConnect.IsEnabled    = $false
    $btnDisconnect.IsEnabled = $false
    $progBar.IsIndeterminate = $true
    if (-not $timer.IsEnabled) { $timer.Start() }
}

function Export-Results {
    $r = $syncHash.Results
    if (-not $r) {
        [System.Windows.MessageBox]::Show($window, 'No results to export. Run a search first.', 'Info') | Out-Null
        return
    }

    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Filter = 'CSV files (*.csv)|*.csv|All files (*.*)|*.*'
    $dlg.DefaultExt = 'csv'
    $ts = Get-Date -Format 'yyyyMMdd_HHmmss'
    $safeUpn = ($txtUPN.Text.Trim() -replace '[^a-zA-Z0-9]+', '_')
    $dlg.FileName = "UserMembership_${safeUpn}_$ts.csv"
    if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }

    $rows = @()
    foreach ($s in $r.Shared) {
        $rows += [PSCustomObject]@{
            Category           = 'Shared Mailbox'
            DisplayName        = $s.DisplayName
            PrimarySmtpAddress = $s.PrimarySmtpAddress
            Access             = $s.Access
            Path               = $s.Path
            GroupType          = ''
            Membership         = ''
        }
    }
    foreach ($d in $r.DL) {
        $rows += [PSCustomObject]@{
            Category           = 'Distribution List'
            DisplayName        = $d.DisplayName
            PrimarySmtpAddress = $d.PrimarySmtpAddress
            Access             = ''
            Path               = ''
            GroupType          = $d.GroupType
            Membership         = $d.Membership
        }
    }
    foreach ($m in $r.M365) {
        $rows += [PSCustomObject]@{
            Category           = 'Microsoft 365 Group'
            DisplayName        = $m.DisplayName
            PrimarySmtpAddress = $m.PrimarySmtpAddress
            Access             = ''
            Path               = ''
            GroupType          = ''
            Membership         = $m.Membership
        }
    }

    $rows | Export-Csv -Path $dlg.FileName -NoTypeInformation -Encoding UTF8
    Add-Log "Exported $($rows.Count) row(s) to $($dlg.FileName)"
    [System.Windows.MessageBox]::Show($window, "Exported $($rows.Count) row(s) to:`n$($dlg.FileName)", 'Export complete') | Out-Null
}
#endregion

#region Background worker script (runs in a separate runspace)
$workerScript = @'
$ErrorActionPreference = 'Stop'

function Write-Log([string]$msg) {
    $line = '[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $msg
    if ($syncHash -and $syncHash.LogQueue) { $syncHash.LogQueue.Enqueue($line) }
}

Write-Log "Worker started (PowerShell $($PSVersionTable.PSVersion))."
Write-Log "TLS SecurityProtocol: $([Net.ServicePointManager]::SecurityProtocol)"

try {
    Import-Module ExchangeOnlineManagement -ErrorAction Stop
    $exoMod = Get-Module ExchangeOnlineManagement | Select-Object -First 1
    Write-Log "ExchangeOnlineManagement module imported (version $($exoMod.Version))."
}
catch {
    Write-Log "Failed to import ExchangeOnlineManagement module: $($_.Exception.Message)"
    $syncHash.Error      = "Failed to import ExchangeOnlineManagement module: $($_.Exception.Message)"
    $syncHash.Status     = 'Error'
    $syncHash.WorkerDead = $true
    $syncHash.Completed  = $true
    return
}

function Get-RecipientAny([string]$Identity) {
    Get-Recipient -Identity $Identity -ErrorAction SilentlyContinue
}

function Get-SharedMailboxes {
    Get-Mailbox -RecipientTypeDetails SharedMailbox -ResultSize Unlimited -ErrorAction Stop
}

function Get-MBPermission([string]$Identity) {
    Get-MailboxPermission -Identity $Identity -ErrorAction Stop
}

function Get-PathDisplay([object[]]$pathKeys) {
    $names = @()
    for ($i = 1; $i -lt $pathKeys.Count; $i++) {
        $k = $pathKeys[$i]
        $n = $k
        if ($cache.GroupMeta.ContainsKey($k)) { $n = $cache.GroupMeta[$k].DisplayName }
        $names += $n
    }
    return ($names -join ' -> ')
}

function Resolve-Trustee([string]$name) {
    if ($trusteeCache.ContainsKey($name)) { return $trusteeCache[$name] }
    $smtp = $null
    $r = Get-RecipientAny -Identity $name
    if ($r -and $r.PrimarySmtpAddress) { $smtp = [string]$r.PrimarySmtpAddress }
    elseif ($name -match '^[^@\s]+@[^@\s]+$') { $smtp = $name }
    $trusteeCache[$name] = $smtp
    return $smtp
}

function Test-NotFoundError($err) {
    $typeName = $err.Exception.GetType().Name
    $fqid     = [string]$err.FullyQualifiedErrorId
    $msg      = [string]$err.Exception.Message
    return ($typeName -match 'NotFound' -or
            $fqid -match 'NotFound' -or
            $msg -match "couldn't be found" -or $msg -match 'could not be found')
}

function Resolve-User([string]$upn) {
    $upn = $upn.Trim()
    if (-not $upn) { return $null }

    # 1) Mailbox by UPN/identity (handles UPN != primary SMTP)
    Write-Log "Resolve attempt 1: Get-Mailbox -Identity '$upn'"
    try {
        $mb = Get-Mailbox -Identity $upn -ErrorAction Stop
        if ($mb) { Write-Log "  Resolved via Get-Mailbox -Identity."; return $mb }
    }
    catch {
        if (Test-NotFoundError $_) { Write-Log '  not found.' }
        else { Write-Log "  Get-Mailbox -Identity failed: $($_.Exception.GetType().FullName): $($_.Exception.Message)" }
    }

    # 2) Recipient by identity (handles SMTP / alias / UPN == SMTP)
    Write-Log "Resolve attempt 2: Get-Recipient -Identity '$upn'"
    try {
        $r = Get-Recipient -Identity $upn -ErrorAction Stop
        if ($r) { Write-Log "  Resolved via Get-Recipient -Identity."; return $r }
    }
    catch {
        if (Test-NotFoundError $_) { Write-Log '  not found.' }
        else { Write-Log "  Get-Recipient -Identity failed: $($_.Exception.GetType().FullName): $($_.Exception.Message)" }
    }

    # 3) Recipient by UPN filter (belt and braces)
    $esc = $upn -replace "'", "''"
    Write-Log "Resolve attempt 3: Get-Recipient -Filter ""UserPrincipalName -eq '$esc'"""
    try {
        $r = @(Get-Recipient -Filter "UserPrincipalName -eq '$esc'" -ResultSize 10 -ErrorAction Stop) | Select-Object -First 1
        if ($r) { Write-Log "  Resolved via Get-Recipient -Filter."; return $r }
    }
    catch {
        if (Test-NotFoundError $_) { Write-Log '  not found.' }
        else { Write-Log "  Get-Recipient -Filter failed: $($_.Exception.GetType().FullName): $($_.Exception.Message)" }
    }

    return $null
}

function Connect-Exo {
    $c = $null
    if (Get-Command Get-ConnectionInformation -ErrorAction SilentlyContinue) {
        $c = @(Get-ConnectionInformation -ErrorAction SilentlyContinue | Where-Object { $_.State -eq 'Connected' })
    }
    if (-not $c -or $c.Count -eq 0) {
        Write-Log 'No active Exchange Online session. Starting interactive sign-in - check your browser window.'
        Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
        Write-Log 'Exchange Online sign-in completed.'
        $c = @(Get-ConnectionInformation -ErrorAction SilentlyContinue | Where-Object { $_.State -eq 'Connected' })
    }
    else {
        Write-Log 'Exchange Online session already active.'
    }
    if ($c -and $c.Count -gt 0) {
        Write-Log "Connected as '$($c[0].UserPrincipalName)' to tenant '$($c[0].TenantID)'."
    }
}

# Persistent state across searches (kept in this runspace)
$cache        = @{ Built = $false; Containers = @{}; GroupMeta = @{} }
$trusteeCache = @{}

while (-not $syncHash.Stop) {
    # ---- Disconnect command ----
    if ($syncHash.DisconnectReq) {
        $syncHash.DisconnectReq = $false
        $syncHash.Completed     = $false
        $syncHash.Error         = $null
        $syncHash.Mode          = 'Disconnect'
        try {
            $syncHash.Status = 'Disconnecting from Exchange Online...'
            Write-Log 'Disconnecting from Exchange Online...'
            Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop
            $syncHash.Connected = $false
            $syncHash.Status    = 'Disconnected'
            Write-Log 'Disconnected from Exchange Online.'
        }
        catch {
            Write-Log "Disconnect error: $($_.Exception.Message)"
            $syncHash.Error  = $_.Exception.Message
            $syncHash.Status = 'Error'
        }
        finally {
            $syncHash.Completed = $true
        }
        continue
    }

    # ---- Connect command ----
    if ($syncHash.ConnectReq) {
        $syncHash.ConnectReq = $false
        $syncHash.Completed  = $false
        $syncHash.Error      = $null
        $syncHash.Mode       = 'Connect'
        try {
            $syncHash.Status = 'Connecting to Exchange Online...'
            Write-Log 'Connect command started.'
            Connect-Exo
            $syncHash.Connected = $true
            $syncHash.Status    = 'Connected'
            Write-Log 'Connected to Exchange Online.'
        }
        catch {
            Write-Log "Connect error: $($_.Exception.Message)"
            $syncHash.Error  = $_.Exception.Message
            $syncHash.Status = 'Error'
        }
        finally {
            $syncHash.Completed = $true
        }
        continue
    }

    if (-not $syncHash.Run) { Start-Sleep -Milliseconds 250; continue }

    $syncHash.Run       = $false
    $syncHash.Completed = $false
    $syncHash.Error     = $null
    $syncHash.Progress  = 0
    $syncHash.Mode      = 'Search'

    try {
        # ---- Connect (if needed) ----
        $syncHash.Status = 'Connecting to Exchange Online...'
        Write-Log 'Search started.'
        $warnCount = 0
        Connect-Exo
        $syncHash.Connected = $true

        if ($syncHash.ForceRebuild) {
            $cache.Built = $false
            $syncHash.ForceRebuild = $false
            Write-Log 'Membership index cache cleared (force rebuild).'
        }

        # ---- Resolve user ----
        $syncHash.Status = "Resolving user: $($syncHash.UPN)"
        Write-Log "Resolving user for input UPN: $($syncHash.UPN)"
        $user = Resolve-User $syncHash.UPN
        if (-not $user) {
            Write-Log "ERROR: Could not resolve a mailbox/recipient for '$($syncHash.UPN)'. Tried Get-Mailbox -Identity, Get-Recipient -Identity and Get-Recipient -Filter on UserPrincipalName."
            throw "Could not find a user for '$($syncHash.UPN)'. Note: the UPN may differ from the primary SMTP address. Tried Get-Mailbox -Identity, Get-Recipient -Identity and Get-Recipient -Filter on UserPrincipalName."
        }
        $userKey    = ([string]$user.PrimarySmtpAddress).ToLowerInvariant()
        $userUpnKey = ([string]$user.UserPrincipalName).ToLowerInvariant()
        Write-Log ("Resolved user -> DisplayName: '{0}' | UPN: '{1}' | Primary SMTP: '{2}' | Type: '{3}'" -f $user.DisplayName, $user.UserPrincipalName, $user.PrimarySmtpAddress, $user.RecipientTypeDetails)

        # ---- Build membership index (once per session) ----
        if (-not $cache.Built) {
            $syncHash.Status = 'Enumerating distribution lists...'
            $dls  = @(Get-DistributionGroup -ResultSize Unlimited -ErrorAction Stop)
            Write-Log "Found $($dls.Count) distribution list(s) (incl. mail-enabled security groups)."
            $syncHash.Status = 'Enumerating Microsoft 365 groups...'
            $grps = @(Get-UnifiedGroup -ResultSize Unlimited -ErrorAction Stop)
            Write-Log "Found $($grps.Count) Microsoft 365 group(s)."
            $total = $dls.Count + $grps.Count
            Write-Log "Building membership index for $total group(s)..."
            $idx = 0

            foreach ($g in $dls) {
                $idx++
                $syncHash.Progress = if ($total -gt 0) { [int](70 * $idx / $total) } else { 0 }
                $syncHash.Status   = "Indexing distribution lists ($idx/$($dls.Count)): $($g.DisplayName)"
                Write-Log "Indexing DL: $($g.DisplayName) <$($g.PrimarySmtpAddress)>"
                $key = ([string]$g.PrimarySmtpAddress).ToLowerInvariant()
                if (-not $key) { Write-Log "  Skipped (no primary SMTP)."; continue }
                $type = if ($g.RecipientTypeDetails -eq 'MailUniversalSecurityGroup') { 'Mail-enabled Security Group' } else { 'Distribution Group' }
                $meta = [PSCustomObject]@{
                    Key                = $key
                    DisplayName        = $g.DisplayName
                    PrimarySmtpAddress = $g.PrimarySmtpAddress
                    Type               = $type
                    Kind               = 'DL'
                }
                $cache.GroupMeta[$key] = $meta
                $gid = if ($g.Guid) { $g.Guid.ToString() }
                       elseif ($g.ExternalDirectoryObjectId) { [string]$g.ExternalDirectoryObjectId }
                       else { [string]$g.Identity }
                try {
                    $members = @(Get-DistributionGroupMember -Identity $gid -ResultSize Unlimited -ErrorAction Stop)
                    Write-Log "  $($members.Count) member(s)"
                }
                catch {
                    Write-Log "  WARNING: could not read members of '$($g.DisplayName)': $($_.Exception.Message)"
                    $warnCount++
                    continue
                }
                foreach ($m in $members) {
                    if (-not $m.PrimarySmtpAddress) { continue }
                    $mk = ([string]$m.PrimarySmtpAddress).ToLowerInvariant()
                    if (-not $cache.Containers.ContainsKey($mk)) { $cache.Containers[$mk] = New-Object 'System.Collections.Generic.List[object]' }
                    $cache.Containers[$mk].Add($meta)
                }
            }

            foreach ($g in $grps) {
                $idx++
                $syncHash.Progress = if ($total -gt 0) { [int](70 * $idx / $total) } else { 0 }
                $syncHash.Status   = "Indexing M365 groups ($($idx - $dls.Count)/$($grps.Count)): $($g.DisplayName)"
                Write-Log "Indexing M365 group: $($g.DisplayName) <$($g.PrimarySmtpAddress)>"
                $key = ([string]$g.PrimarySmtpAddress).ToLowerInvariant()
                if (-not $key) { Write-Log "  Skipped (no primary SMTP)."; continue }
                $meta = [PSCustomObject]@{
                    Key                = $key
                    DisplayName        = $g.DisplayName
                    PrimarySmtpAddress = $g.PrimarySmtpAddress
                    Type               = 'Microsoft 365 Group'
                    Kind               = 'M365'
                }
                $cache.GroupMeta[$key] = $meta
                $gid = if ($g.Guid) { $g.Guid.ToString() }
                       elseif ($g.ExternalDirectoryObjectId) { [string]$g.ExternalDirectoryObjectId }
                       else { [string]$g.Identity }
                try {
                    $members = @(Get-UnifiedGroupLinks -Identity $gid -LinkType Members -ResultSize Unlimited -ErrorAction Stop)
                    Write-Log "  $($members.Count) member(s)"
                }
                catch {
                    Write-Log "  WARNING: could not read members of '$($g.DisplayName)': $($_.Exception.Message)"
                    $warnCount++
                    continue
                }
                foreach ($m in $members) {
                    if (-not $m.PrimarySmtpAddress) { continue }
                    $mk = ([string]$m.PrimarySmtpAddress).ToLowerInvariant()
                    if (-not $cache.Containers.ContainsKey($mk)) { $cache.Containers[$mk] = New-Object 'System.Collections.Generic.List[object]' }
                    $cache.Containers[$mk].Add($meta)
                }
            }
            $cache.Built = $true
            Write-Log "Membership index built ($total group(s), $($cache.Containers.Count) unique member key(s))."
        }

        # ---- Transitive (nested) membership resolution via BFS ----
        $syncHash.Status = 'Resolving transitive group membership...'
        $transitive = @{}
        $visited    = @{}
        $q = New-Object System.Collections.Queue
        $q.Enqueue([PSCustomObject]@{ Key = $userKey; Depth = 0; Path = @($userKey) })
        if ($userUpnKey -and $userUpnKey -ne $userKey) {
            $q.Enqueue([PSCustomObject]@{ Key = $userUpnKey; Depth = 0; Path = @($userUpnKey) })
        }
        $visited[$userKey]    = $true
        $visited[$userUpnKey] = $true

        while ($q.Count -gt 0) {
            $item = $q.Dequeue()
            $parents = $cache.Containers[$item.Key]
            if (-not $parents) { continue }
            foreach ($g in $parents) {
                if ($transitive.ContainsKey($g.Key)) { continue }
                $newPath = @($item.Path) + $g.Key
                $transitive[$g.Key] = [PSCustomObject]@{ Group = $g; Depth = $item.Depth; Path = $newPath }
                if (-not $visited.ContainsKey($g.Key)) {
                    $visited[$g.Key] = $true
                    $q.Enqueue([PSCustomObject]@{ Key = $g.Key; Depth = $item.Depth + 1; Path = $newPath })
                }
            }
        }

        # ---- Categorize group results ----
        $directCount = @($transitive.Values | Where-Object { $_.Depth -eq 0 }).Count
        $nestedCount = $transitive.Count - $directCount
        Write-Log "Transitive group membership resolved: $($transitive.Count) group(s) ($directCount direct, $nestedCount nested)."
        $dlResults   = @()
        $m365Results = @()
        foreach ($k in $transitive.Keys) {
            $t = $transitive[$k]
            $g = $t.Group
            $membership = if ($t.Depth -eq 0) { 'Direct' } else { 'Nested: ' + (Get-PathDisplay $t.Path) }
            if ($g.Kind -eq 'DL') {
                $dlResults += [PSCustomObject]@{
                    DisplayName        = $g.DisplayName
                    PrimarySmtpAddress = $g.PrimarySmtpAddress
                    GroupType          = $g.Type
                    Membership         = $membership
                }
            }
            else {
                $m365Results += [PSCustomObject]@{
                    DisplayName        = $g.DisplayName
                    PrimarySmtpAddress = $g.PrimarySmtpAddress
                    Membership         = $membership
                }
            }
        }
        $dlResults   = @($dlResults   | Sort-Object DisplayName)
        $m365Results = @($m365Results | Sort-Object DisplayName)

        # ---- Shared mailbox Full Access ----
        $syncHash.Status = 'Enumerating shared mailboxes...'
        $smbxs    = @(Get-SharedMailboxes)
        $totalMB  = $smbxs.Count
        Write-Log "Found $totalMB shared mailbox(es). Checking Full Access permissions..."
        $sharedResults = @()
        $mbIdx = 0
        foreach ($mb in $smbxs) {
            $mbIdx++
            $syncHash.Progress = if ($totalMB -gt 0) { 70 + [int](30 * $mbIdx / $totalMB) } else { 100 }
            $syncHash.Status   = "Checking shared mailboxes ($mbIdx/$totalMB): $($mb.DisplayName)"
            $mbId = if ($mb.Guid) { $mb.Guid.ToString() }
                    elseif ($mb.ExternalDirectoryObjectId) { [string]$mb.ExternalDirectoryObjectId }
                    else { [string]$mb.PrimarySmtpAddress }
            try {
                $perms = @(Get-MBPermission -Identity $mbId)
            }
            catch {
                Write-Log "  WARNING: could not read permissions of '$($mb.DisplayName)': $($_.Exception.Message)"
                $warnCount++
                continue
            }
            if (-not $perms) { continue }

            $bestDepth = [int]::MaxValue
            $bestPath  = $null
            foreach ($p in $perms) {
                if (-not ((@($p.AccessRights) -join ',') -match 'FullAccess')) { continue }
                if ($p.Deny -eq $true) { continue }
                if ($p.IsInherited) { continue }
                $u = [string]$p.User
                if ($u -eq 'NT AUTHORITY\SELF' -or $u -match '^S-1-5-') { continue }

                $tSmtp = Resolve-Trustee $u
                if (-not $tSmtp) {
                    Write-Log "  Trustee '$u' on '$($mb.DisplayName)' could not be resolved - skipped."
                    continue
                }
                $tk = $tSmtp.ToLowerInvariant()

                if ($tk -eq $userKey -or $tk -eq $userUpnKey) {
                    $d = -1; $path = 'Direct (Full Access)'
                }
                elseif ($transitive.ContainsKey($tk)) {
                    $tt = $transitive[$tk]
                    $d = $tt.Depth
                    if ($d -eq 0) { $path = 'Via group: ' + $tt.Group.DisplayName }
                    else { $path = 'Nested: ' + (Get-PathDisplay $tt.Path) }
                }
                else { continue }

                if ($d -lt $bestDepth) { $bestDepth = $d; $bestPath = $path }
            }

            if ($null -ne $bestPath) {
                Write-Log "  MATCH: $($mb.DisplayName) <$($mb.PrimarySmtpAddress)> -> $bestPath"
                $sharedResults += [PSCustomObject]@{
                    DisplayName        = $mb.DisplayName
                    PrimarySmtpAddress = $mb.PrimarySmtpAddress
                    Access             = 'Full Access'
                    Path               = $bestPath
                }
            }
        }

        $syncHash.Progress = 100
        $syncHash.Results = [PSCustomObject]@{
            Shared  = $sharedResults
            DL      = $dlResults
            M365    = $m365Results
            Summary = "User: $($user.DisplayName) <$($user.PrimarySmtpAddress)>  |  Shared mailboxes: $($sharedResults.Count)  |  Distribution lists: $($dlResults.Count)  |  M365 groups: $($m365Results.Count)"
        }
        $syncHash.Status = 'Done'
        Write-Log "Done. Shared mailboxes: $($sharedResults.Count) | Distribution lists: $($dlResults.Count) | M365 groups: $($m365Results.Count) | Warnings: $warnCount"
    }
    catch {
        Write-Log "ERROR: $($_.Exception.Message)"
        $syncHash.Error  = $_.Exception.Message
        $syncHash.Status = 'Error'
    }
    finally {
        $syncHash.Completed = $true
    }
}

try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch {}
'@
#endregion

#region Shared state + background runspace
$syncHash = [hashtable]::Synchronized(@{
    UPN          = ''
    Run          = $false
    Stop         = $false
    ForceRebuild = $false
    ConnectReq   = $false
    DisconnectReq = $false
    Connected    = $false
    Completed    = $false
    Mode         = ''
    Error        = $null
    Status       = 'Idle - enter a UPN and click Search.'
    Progress     = 0
    Results      = $null
    WorkerDead   = $false
    LogQueue     = New-Object 'System.Collections.Concurrent.ConcurrentQueue[string]'
    LogFile      = $logFile
})

$runspace = [runspacefactory]::CreateRunspace()
$runspace.Open()
$runspace.SessionStateProxy.SetVariable('syncHash', $syncHash)

$ps = [powershell]::Create()
$ps.Runspace = $runspace
$ps.AddScript($workerScript) | Out-Null
$null = $ps.BeginInvoke()
#endregion

#region UI timer (polls worker state and updates controls on the UI thread)
$timer = New-Object System.Windows.Threading.DispatcherTimer
$timer.Interval = [TimeSpan]::FromMilliseconds(250)
$timer.Add_Tick({
    # Drain log queue -> log pane + log file
    $dequeued = ''
    $sb = New-Object System.Text.StringBuilder
    while ($syncHash.LogQueue.TryDequeue([ref]$dequeued)) {
        $null = $sb.AppendLine($dequeued)
        $txtLog.AppendText($dequeued + "`r`n")
    }
    if ($sb.Length -gt 0) {
        $txtLog.ScrollToEnd()
        try { [System.IO.File]::AppendAllText($syncHash.LogFile, $sb.ToString()) } catch {}
    }

    $txtStatus.Text = [string]$syncHash.Status
    if ($syncHash.Progress -gt 0 -or $syncHash.Completed) { $progBar.IsIndeterminate = $false }
    $progBar.Value = [double]$syncHash.Progress

    if ($syncHash.Completed) {
        $timer.Stop()
        $btnSearch.IsEnabled  = $true
        $btnRefresh.IsEnabled = $true
        $progBar.IsIndeterminate = $false
        Update-ConnectionButtons

        if ($syncHash.WorkerDead) {
            $btnSearch.IsEnabled     = $false
            $btnRefresh.IsEnabled    = $false
            $btnConnect.IsEnabled    = $false
            $btnDisconnect.IsEnabled = $false
        }

        if ($syncHash.Error) {
            [System.Windows.MessageBox]::Show($window, "Error: $($syncHash.Error)", 'Error') | Out-Null
        }
        elseif ($syncHash.Mode -eq 'Search') {
            $r = $syncHash.Results
            if ($r) {
                $dgShared.ItemsSource = $r.Shared
                $dgDL.ItemsSource     = $r.DL
                $dgM365.ItemsSource   = $r.M365
                $txtStatus.Text       = $r.Summary
            }
        }
        $syncHash.Completed = $false
    }
})
$timer.Start()
#endregion

#region Wire up control events
$btnSearch.Add_Click({ Start-Search })

$btnRefresh.Add_Click({
    Add-Log 'Refresh index requested.'
    $syncHash.ForceRebuild = $true
    if ($txtUPN.Text.Trim()) { Start-Search }
    else { $txtStatus.Text = 'Membership index will be rebuilt on the next search.' }
})

$btnExport.Add_Click({ Export-Results })

$btnConnect.Add_Click({ Request-Connect })
$btnDisconnect.Add_Click({ Request-Disconnect })

$btnClose.Add_Click({ $window.Close() })

$window.Add_Closed({
    $syncHash.Stop = $true
    try { $timer.Stop() } catch {}
    Start-Sleep -Milliseconds 300
    try { $ps.Dispose() } catch {}
    try { $runspace.Dispose() } catch {}
})
#endregion

# Run the window (blocks until closed)
$txtStatus.Text = 'Idle - enter a UPN and click Search.'
$progBar.Value = 0
Update-ConnectionButtons
Add-Log "GUI ready. Log file: $logFile"
$window.ShowDialog() | Out-Null