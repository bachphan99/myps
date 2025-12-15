<# 
ServiceDesk User Administration Tool (WPF)

Instructions:
- Input users: paste one UPN/email per line in "Users input". Use "Single user" mode for one UPN/email; use "Bulk (list)" to apply actions to all lines.
- Connections: 
  - Microsoft Graph: click "Connect Graph" and sign in with an admin account. Requested scopes: User.ReadWrite.All, Group.ReadWrite.All, Directory.ReadWrite.All, AuditLog.Read.All, Organization.Read.All, TeamMember.ReadWriteAll, Team.ReadBasic.All.
  - Exchange Online: click "Connect Exchange", enter admin credentials, or use admin UPN with modern auth prompt.
- Permissions: admin must have rights to manage users, groups/DLs, Teams membership, and licenses.
- Usage:
  - Click "Check status" to populate the grid for all input users.
  - Select a target Group/DL/Team or License SKU from pickers, then click the action button.
  - Use "Dry-run" to preview actions without changes. Confirmations appear for destructive operations.
  - Use "Export CSV/JSON" to save the results grid.
- Logging: actions are written to %ProgramData%\ServiceDeskUserTool\logs\YYYYMMDD.log with timestamp, admin UPN, action, targets, resource, and result.
- Safety: warns if more than 50 users are in bulk operations; adds small delays to avoid throttling.

powershell -NoProfile -ExecutionPolicy Bypass -Sta -File .\ServiceDeskUserTool.ps1
#>

Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Windows.Forms

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$Global:AppState = [pscustomobject]@{
    GraphConnected     = $false
    ExchangeConnected  = $false
    AdminUpn           = $null
    GraphScopes        = @(
        'User.ReadWrite.All',
        'Group.ReadWrite.All',
        'Directory.ReadWrite.All',
        'AuditLog.Read.All',
        'Organization.Read.All',
        'TeamMember.ReadWrite.All',
        'Team.ReadBasic.All'
    )
    Results            = New-Object "System.Collections.ObjectModel.ObservableCollection[psobject]"
    SubscribedSkus     = @()
    SkuMap             = @{}
    GroupsCache        = @()
    DlCache            = @()
    TeamsCache         = @()
    DryRun             = $false
    ContinueOnError    = $true
    LogFile            = Join-Path $env:ProgramData "ServiceDeskUserTool\logs\$(Get-Date -Format 'yyyyMMdd').log"
}

function Ensure-LogPath {
    $dir = Split-Path $Global:AppState.LogFile -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
}

function Write-Log {
    param(
        [string]$Message,
        [string]$Level = 'INFO'
    )
    Ensure-LogPath
    $line = "{0} [{1}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Add-Content -Path $Global:AppState.LogFile -Value $line
    if ($script:LogTextBox) {
        $script:LogTextBox.AppendText("$line`r`n")
        $script:LogTextBox.ScrollToEnd()
    }
}

function Ensure-Modules {
    $baseModules = @(
        @{ Name='Microsoft.Graph'; MinVersion='2.19.0' },
        @{ Name='ExchangeOnlineManagement'; MinVersion='3.4.0' }
    )
    foreach ($m in $baseModules) {
        if (-not (Get-Module -ListAvailable -Name $m.Name)) {
            try {
                Write-Log "Installing module $($m.Name)" 'INFO'
                Install-Module -Name $m.Name -Scope CurrentUser -Force -MinimumVersion $m.MinVersion -AllowClobber
            } catch {
                Write-Log "Failed to install module $($m.Name): $($_.Exception.Message)" 'ERROR'
                [System.Windows.MessageBox]::Show("Failed to install module $($m.Name). Please install manually.", "Module install error", 'OK', 'Error') | Out-Null
                throw
            }
        }
    }
    # Import only required Graph submodules to avoid function capacity limit
    $graphSubModules = @(
        'Microsoft.Graph.Authentication',
        'Microsoft.Graph.Users',
        'Microsoft.Graph.Users.Actions',
        'Microsoft.Graph.Groups',
        'Microsoft.Graph.Groups.Actions',
        'Microsoft.Graph.Teams',
        'Microsoft.Graph.Teams.Actions',
        'Microsoft.Graph.Identity.DirectoryManagement'
    )
    foreach ($gm in $graphSubModules) {
        try {
            Import-Module $gm -ErrorAction Stop
        } catch {
            Write-Log "Failed to import Graph submodule ${gm}: $($_.Exception.Message)" 'Warning'
        }
    }
    Import-Module ExchangeOnlineManagement -ErrorAction Stop
}

function Show-Toast {
    param(
        [string]$Text,
        [ValidateSet('Info','Success','Warning','Error')][string]$Kind = 'Info'
    )
    $color = switch ($Kind) {
        'Success' { 'DarkGreen' }
        'Warning' { 'Goldenrod' }
        'Error'   { 'DarkRed' }
        default   { 'SteelBlue' }
    }
    $script:StatusTextBlock.Text = $Text
    $script:StatusTextBlock.Foreground = [System.Windows.Media.Brushes]::$color
}

function Set-Loading {
    param([bool]$IsLoading)
    if ($IsLoading) {
        $script:ProgressBar.IsIndeterminate = $true
        $script:ProgressBar.Visibility = 'Visible'
    } else {
        $script:ProgressBar.IsIndeterminate = $false
        $script:ProgressBar.Visibility = 'Collapsed'
    }
}

function Get-InputUsers {
    $raw = $script:UsersInputTextBox.Text -split "`r?`n"
    $trimmed = $raw | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' }
    if ($script:ModeSingleRadio.IsChecked) {
        if ($trimmed.Count -gt 1) { $trimmed = @($trimmed[0]) }
    }
    $valid = @()
    foreach ($u in $trimmed) {
        if ($u -match '^[^@\s]+@[^@\s]+\.[^@\s]+$') { $valid += $u }
        else { Write-Log "Skipping invalid UPN/email: $u" 'Warning' }
    }
    if ($valid.Count -gt 50 -and $script:ModeBulkRadio.IsChecked) {
        [System.Windows.MessageBox]::Show("Warning: $($valid.Count) users selected. This may take a while.", "Bulk size warning", 'OK', 'Warning') | Out-Null
    }
    return $valid
}

function Connect-Graph {
    try {
        Ensure-Modules
        Set-Loading $true
        Show-Toast "Connecting to Microsoft Graph..." 'Info'
        Connect-MgGraph -Scopes $Global:AppState.GraphScopes -ErrorAction Stop
        Select-MgProfile -Name 'v1.0'
        $Global:AppState.GraphConnected = $true
        $me = Get-MgContext
        $Global:AppState.AdminUpn = $me.Account
        Write-Log "Connected to Graph as $($Global:AppState.AdminUpn)" 'Success'
        Show-Toast "Connected to Graph as $($Global:AppState.AdminUpn)" 'Success'
        Refresh-Selectors
        Refresh-Skus
    } catch {
        $msg = $_.Exception.Message
        Write-Log "Graph connection failed: $msg" 'Error'
        Show-Toast "Graph connection failed" 'Error'
        [System.Windows.MessageBox]::Show("Graph connection failed: $msg", "Error", 'OK', 'Error') | Out-Null
    } finally {
        Set-Loading $false
    }
}

function Connect-Exchange {
    try {
        Ensure-Modules
        Set-Loading $true
        Show-Toast "Connecting to Exchange Online..." 'Info'
        $cred = Get-Credential -Message "Enter Exchange admin credentials"
        Connect-ExchangeOnline -Credential $cred -ShowProgress:$false -ErrorAction Stop
        $Global:AppState.ExchangeConnected = $true
        $Global:AppState.AdminUpn = $cred.UserName
        Write-Log "Connected to Exchange as $($Global:AppState.AdminUpn)" 'Success'
        Show-Toast "Connected to Exchange as $($Global:AppState.AdminUpn)" 'Success'
        Refresh-Selectors
    } catch {
        $msg = $_.Exception.Message
        Write-Log "Exchange connection failed: $msg" 'Error'
        Show-Toast "Exchange connection failed" 'Error'
        [System.Windows.MessageBox]::Show("Exchange connection failed: $msg", "Error", 'OK', 'Error') | Out-Null
    } finally {
        Set-Loading $false
    }
}

function Refresh-Skus {
    if (-not $Global:AppState.GraphConnected) { return }
    try {
        $skus = Get-MgSubscribedSku -All
        $Global:AppState.SubscribedSkus = $skus
        $map = @{}
        foreach ($s in $skus) {
            $map[$s.SkuId] = $s.SkuPartNumber
        }
        $Global:AppState.SkuMap = $map
        $script:LicenseComboBox.ItemsSource = $skus
        $script:LicenseComboBox.DisplayMemberPath = 'SkuPartNumber'
        $script:LicenseComboBox.SelectedValuePath = 'SkuId'
    } catch {
        Write-Log "Failed to fetch subscribed SKUs: $($_.Exception.Message)" 'Error'
    }
}

function Refresh-Selectors {
    if ($Global:AppState.GraphConnected) {
        try {
            $groups = Get-MgGroup -All -Property "id,displayName,groupTypes"
            $Global:AppState.GroupsCache = $groups
            $script:GroupsComboBox.ItemsSource = $groups
            $script:GroupsComboBox.DisplayMemberPath = 'DisplayName'
            $script:GroupsComboBox.SelectedValuePath = 'Id'
        } catch {
            Write-Log "Failed to fetch groups: $($_.Exception.Message)" 'Error'
        }
        try {
            $teams = Get-MgTeam -All -Property "id,displayName"
            $Global:AppState.TeamsCache = $teams
            $script:TeamsComboBox.ItemsSource = $teams
            $script:TeamsComboBox.DisplayMemberPath = 'DisplayName'
            $script:TeamsComboBox.SelectedValuePath = 'Id'
        } catch {
            Write-Log "Failed to fetch teams: $($_.Exception.Message)" 'Error'
        }
    }
    if ($Global:AppState.ExchangeConnected) {
        try {
            $dls = Get-DistributionGroup -ResultSize Unlimited
            $Global:AppState.DlCache = $dls
            $script:DLComboBox.ItemsSource = $dls
            $script:DLComboBox.DisplayMemberPath = 'DisplayName'
            $script:DLComboBox.SelectedValuePath = 'Identity'
        } catch {
            Write-Log "Failed to fetch distribution groups: $($_.Exception.Message)" 'Error'
        }
    }
}

function Resolve-User {
    param([string]$Upn)
    $user = $null
    try {
        $user = Get-MgUser -UserId $Upn -Property "id,displayName,userPrincipalName,mail,accountEnabled,createdDateTime,lastPasswordChangeDateTime"
    } catch {
        Write-Log "User not found in Graph: $Upn" 'Warning'
    }
    return $user
}

function Get-UserStatus {
    param([string]$Upn)
    $result = [pscustomobject]@{
        UPN                 = $Upn
        Enabled             = $null
        Licenses            = ''
        GroupCount          = 0
        DlCount             = 0
        TeamsCount          = 0
        MailboxType         = ''
        HiddenFromGAL       = $null
        LitigationHold      = $null
        LastPasswordChange  = $null
        Message             = ''
    }
    try {
        if ($Global:AppState.GraphConnected) {
            $u = Resolve-User -Upn $Upn
            if ($u) {
                $result.Enabled = $u.AccountEnabled
                $result.LastPasswordChange = $u.LastPasswordChangeDateTime
                $lic = Get-MgUserLicenseDetail -UserId $u.Id -All
                if ($lic) {
                    $result.Licenses = ($lic | ForEach-Object { 
                        if ($_.SkuPartNumber) { $_.SkuPartNumber } 
                        elseif ($Global:AppState.SkuMap.ContainsKey($_.SkuId)) { $Global:AppState.SkuMap[$_.SkuId] } 
                        else { $_.SkuId } 
                    }) -join ', '
                }
                $memberOf = Get-MgUserMemberOf -UserId $u.Id -All
                $grpCount = 0
                $m365Count = 0
                foreach ($m in $memberOf) {
                    $otype = $m.AdditionalProperties['@odata.type']
                    if ($otype -eq '#microsoft.graph.group') {
                        $grpCount++
                        $gt = $m.AdditionalProperties['groupTypes']
                        if ($gt -and ($gt -contains 'Unified')) { $m365Count++ }
                    }
                }
                $result.GroupCount = $grpCount
                $teams = Get-MgUserJoinedTeam -UserId $u.Id -All
                $result.TeamsCount = ($teams | Measure-Object).Count
            }
        }
        if ($Global:AppState.ExchangeConnected) {
            try {
                $mbx = Get-Mailbox -Identity $Upn -ErrorAction Stop
                $result.MailboxType = $mbx.RecipientTypeDetails
                $result.HiddenFromGAL = $mbx.HiddenFromAddressListsEnabled
                $result.LitigationHold = $mbx.LitigationHoldEnabled
                # DL membership count (approximate; may be slow)
                $dlCount = 0
                foreach ($dl in $Global:AppState.DlCache) {
                    try {
                        $members = Get-DistributionGroupMember -Identity $dl.Identity -ResultSize Unlimited
                        if ($members.PrimarySmtpAddress -contains $Upn -or $members.Name -contains $Upn) { $dlCount++ }
                    } catch { }
                }
                $result.DlCount = $dlCount
            } catch {
                Write-Log "Mailbox not found or inaccessible for ${Upn}: $($_.Exception.Message)" 'Warning'
            }
        }
        $result.Message = 'OK'
    } catch {
        $result.Message = $_.Exception.Message
        Write-Log "Status check error for ${Upn}: $($result.Message)" 'Error'
    }
    return $result
}

function Confirm-Action {
    param([string]$Text)
    $res = [System.Windows.MessageBox]::Show($Text, "Confirm", 'YesNo', 'Warning')
    return ($res -eq 'Yes')
}

function Invoke-Bulk {
    param(
        [string]$ActionName,
        [string[]]$Users,
        [scriptblock]$Handler
    )
    Set-Loading $true
    try {
        $i = 0
        foreach ($u in $Users) {
            $i++
            Show-Toast "$ActionName ($i/$($Users.Count)) on $u" 'Info'
            try {
                & $Handler $u
                Write-Log "$ActionName succeeded for $u" 'Success'
            } catch {
                Write-Log "$ActionName failed for ${u}: $($_.Exception.Message)" 'Error'
                if (-not $Global:AppState.ContinueOnError) { throw }
            }
            Start-Sleep -Milliseconds 250
        }
        Show-Toast "$ActionName completed" 'Success'
    } finally {
        Set-Loading $false
    }
}

function Action-AddToGroup {
    $g = $script:GroupsComboBox.SelectedItem
    if (-not $g) { [System.Windows.MessageBox]::Show("Select a Security/M365 Group first.", "No group", 'OK', 'Warning') | Out-Null; return }
    $users = Get-InputUsers
    if (-not $users.Count) { return }
    if (-not $Global:AppState.GraphConnected) { [System.Windows.MessageBox]::Show("Connect Graph first.", "Not connected", 'OK', 'Warning') | Out-Null; return }
    if ($Global:AppState.DryRun) {
        foreach ($u in $users) { Write-Log "[Dry-run] Add $u to Group '$($g.DisplayName)' ($($g.Id))" 'Info' }
        Show-Toast "Dry-run complete" 'Info'; return
    }
    if (-not (Confirm-Action "Add selected users to group '$($g.DisplayName)'?")) { return }
    Invoke-Bulk -ActionName "Add to Group '$($g.DisplayName)'" -Users $users -Handler {
        param($u)
        $user = Resolve-User -Upn $u
        if ($user) {
            Add-MgGroupMember -GroupId $g.Id -DirectoryObjectId $user.Id
        } else { throw "User not found: $u" }
    }
}

function Action-RemoveFromGroup {
    $g = $script:GroupsComboBox.SelectedItem
    if (-not $g) { [System.Windows.MessageBox]::Show("Select a Security/M365 Group first.", "No group", 'OK', 'Warning') | Out-Null; return }
    $users = Get-InputUsers
    if (-not $users.Count) { return }
    if (-not $Global:AppState.GraphConnected) { [System.Windows.MessageBox]::Show("Connect Graph first.", "Not connected", 'OK', 'Warning') | Out-Null; return }
    if ($Global:AppState.DryRun) {
        foreach ($u in $users) { Write-Log "[Dry-run] Remove $u from Group '$($g.DisplayName)' ($($g.Id))" 'Info' }
        Show-Toast "Dry-run complete" 'Info'; return
    }
    if (-not (Confirm-Action "Remove selected users from group '$($g.DisplayName)'?")) { return }
    Invoke-Bulk -ActionName "Remove from Group '$($g.DisplayName)'" -Users $users -Handler {
        param($u)
        $user = Resolve-User -Upn $u
        if ($user) {
            Remove-MgGroupMemberByRef -GroupId $g.Id -DirectoryObjectId $user.Id
        } else { throw "User not found: $u" }
    }
}

function Action-AddToDL {
    $dl = $script:DLComboBox.SelectedItem
    if (-not $dl) { [System.Windows.MessageBox]::Show("Select a Distribution List first.", "No DL", 'OK', 'Warning') | Out-Null; return }
    $users = Get-InputUsers
    if (-not $users.Count) { return }
    if (-not $Global:AppState.ExchangeConnected) { [System.Windows.MessageBox]::Show("Connect Exchange first.", "Not connected", 'OK', 'Warning') | Out-Null; return }
    if ($Global:AppState.DryRun) {
        foreach ($u in $users) { Write-Log "[Dry-run] Add $u to DL '$($dl.DisplayName)' ($($dl.Identity))" 'Info' }
        Show-Toast "Dry-run complete" 'Info'; return
    }
    if (-not (Confirm-Action "Add selected users to DL '$($dl.DisplayName)'?")) { return }
    Invoke-Bulk -ActionName "Add to DL '$($dl.DisplayName)'" -Users $users -Handler {
        param($u)
        Add-DistributionGroupMember -Identity $dl.Identity -Member $u -BypassSecurityGroupManagerCheck
    }
}

function Action-RemoveFromDL {
    $dl = $script:DLComboBox.SelectedItem
    if (-not $dl) { [System.Windows.MessageBox]::Show("Select a Distribution List first.", "No DL", 'OK', 'Warning') | Out-Null; return }
    $users = Get-InputUsers
    if (-not $users.Count) { return }
    if (-not $Global:AppState.ExchangeConnected) { [System.Windows.MessageBox]::Show("Connect Exchange first.", "Not connected", 'OK', 'Warning') | Out-Null; return }
    if ($Global:AppState.DryRun) {
        foreach ($u in $users) { Write-Log "[Dry-run] Remove $u from DL '$($dl.DisplayName)' ($($dl.Identity))" 'Info' }
        Show-Toast "Dry-run complete" 'Info'; return
    }
    if (-not (Confirm-Action "Remove selected users from DL '$($dl.DisplayName)'?")) { return }
    Invoke-Bulk -ActionName "Remove from DL '$($dl.DisplayName)'" -Users $users -Handler {
        param($u)
        Remove-DistributionGroupMember -Identity $dl.Identity -Member $u -Confirm:$false
    }
}

function Action-AddToTeam {
    $team = $script:TeamsComboBox.SelectedItem
    if (-not $team) { [System.Windows.MessageBox]::Show("Select a Team first.", "No Team", 'OK', 'Warning') | Out-Null; return }
    $users = Get-InputUsers
    if (-not $users.Count) { return }
    if (-not $Global:AppState.GraphConnected) { [System.Windows.MessageBox]::Show("Connect Graph first.", "Not connected", 'OK', 'Warning') | Out-Null; return }
    if ($Global:AppState.DryRun) {
        foreach ($u in $users) { Write-Log "[Dry-run] Add $u to Team '$($team.DisplayName)' ($($team.Id))" 'Info' }
        Show-Toast "Dry-run complete" 'Info'; return
    }
    if (-not (Confirm-Action "Add selected users to Team '$($team.DisplayName)'?")) { return }
    Invoke-Bulk -ActionName "Add to Team '$($team.DisplayName)'" -Users $users -Handler {
        param($u)
        $user = Resolve-User -Upn $u
        if ($user) {
            Add-MgTeamMember -TeamId $team.Id -UserId $user.Id -Roles @()
        } else { throw "User not found: $u" }
    }
}

function Action-RemoveFromTeam {
    $team = $script:TeamsComboBox.SelectedItem
    if (-not $team) { [System.Windows.MessageBox]::Show("Select a Team first.", "No Team", 'OK', 'Warning') | Out-Null; return }
    $users = Get-InputUsers
    if (-not $users.Count) { return }
    if (-not $Global:AppState.GraphConnected) { [System.Windows.MessageBox]::Show("Connect Graph first.", "Not connected", 'OK', 'Warning') | Out-Null; return }
    if ($Global:AppState.DryRun) {
        foreach ($u in $users) { Write-Log "[Dry-run] Remove $u from Team '$($team.DisplayName)' ($($team.Id))" 'Info' }
        Show-Toast "Dry-run complete" 'Info'; return
    }
    if (-not (Confirm-Action "Remove selected users from Team '$($team.DisplayName)'?")) { return }
    Invoke-Bulk -ActionName "Remove from Team '$($team.DisplayName)'" -Users $users -Handler {
        param($u)
        $user = Resolve-User -Upn $u
        if ($user) {
            Remove-MgTeamMember -TeamId $team.Id -UserId $user.Id
        } else { throw "User not found: $u" }
    }
}

function Action-AssignLicense {
    $sku = $script:LicenseComboBox.SelectedItem
    if (-not $sku) { [System.Windows.MessageBox]::Show("Select a License SKU first.", "No SKU", 'OK', 'Warning') | Out-Null; return }
    $users = Get-InputUsers
    if (-not $users.Count) { return }
    if (-not $Global:AppState.GraphConnected) { [System.Windows.MessageBox]::Show("Connect Graph first.", "Not connected", 'OK', 'Warning') | Out-Null; return }
    if ($Global:AppState.DryRun) {
        foreach ($u in $users) { Write-Log "[Dry-run] Assign license $($sku.SkuPartNumber) to $u" 'Info' }
        Show-Toast "Dry-run complete" 'Info'; return
    }
    Invoke-Bulk -ActionName "Assign license $($sku.SkuPartNumber)" -Users $users -Handler {
        param($u)
        $user = Resolve-User -Upn $u
        if ($user) {
            Set-MgUserLicense -UserId $user.Id -AddLicenses @{SkuId=$sku.SkuId; DisabledPlans=@() }
        } else { throw "User not found: $u" }
    }
}

function Action-RemoveLicense {
    $sku = $script:LicenseComboBox.SelectedItem
    if (-not $sku) { [System.Windows.MessageBox]::Show("Select a License SKU first.", "No SKU", 'OK', 'Warning') | Out-Null; return }
    $users = Get-InputUsers
    if (-not $users.Count) { return }
    if (-not $Global:AppState.GraphConnected) { [System.Windows.MessageBox]::Show("Connect Graph first.", "Not connected", 'OK', 'Warning') | Out-Null; return }
    if ($Global:AppState.DryRun) {
        foreach ($u in $users) { Write-Log "[Dry-run] Remove license $($sku.SkuPartNumber) from $u" 'Info' }
        Show-Toast "Dry-run complete" 'Info'; return
    }
    Invoke-Bulk -ActionName "Remove license $($sku.SkuPartNumber)" -Users $users -Handler {
        param($u)
        $user = Resolve-User -Upn $u
        if ($user) {
            Set-MgUserLicense -UserId $user.Id -RemoveLicenses @($sku.SkuId)
        } else { throw "User not found: $u" }
    }
}

function Action-DisableAccount {
    $users = Get-InputUsers
    if (-not $users.Count) { return }
    if (-not $Global:AppState.GraphConnected) { [System.Windows.MessageBox]::Show("Connect Graph first.", "Not connected", 'OK', 'Warning') | Out-Null; return }
    if ($Global:AppState.DryRun) {
        foreach ($u in $users) { Write-Log "[Dry-run] Disable account for $u" 'Info' }
        Show-Toast "Dry-run complete" 'Info'; return
    }
    if (-not (Confirm-Action "Disable selected user accounts?")) { return }
    Invoke-Bulk -ActionName "Disable account" -Users $users -Handler {
        param($u)
        $user = Resolve-User -Upn $u
        if ($user) {
            Set-MgUser -UserId $user.Id -AccountEnabled:$false
        } else { throw "User not found: $u" }
    }
}

function Action-RevokeSessions {
    $users = Get-InputUsers
    if (-not $users.Count) { return }
    if (-not $Global:AppState.GraphConnected) { [System.Windows.MessageBox]::Show("Connect Graph first.", "Not connected", 'OK', 'Warning') | Out-Null; return }
    if ($Global:AppState.DryRun) {
        foreach ($u in $users) { Write-Log "[Dry-run] Revoke sessions for $u" 'Info' }
        Show-Toast "Dry-run complete" 'Info'; return
    }
    if (-not (Confirm-Action "Revoke sign-in sessions for selected users?")) { return }
    Invoke-Bulk -ActionName "Revoke sessions" -Users $users -Handler {
        param($u)
        $user = Resolve-User -Upn $u
        if ($user) {
            Revoke-MgUserSignInSession -UserId $user.Id
        } else { throw "User not found: $u" }
    }
}

function Action-HideFromGal {
    $users = Get-InputUsers
    if (-not $users.Count) { return }
    if (-not $Global:AppState.ExchangeConnected) { [System.Windows.MessageBox]::Show("Connect Exchange first.", "Not connected", 'OK', 'Warning') | Out-Null; return }
    if ($Global:AppState.DryRun) {
        foreach ($u in $users) { Write-Log "[Dry-run] Hide from GAL $u" 'Info' }
        Show-Toast "Dry-run complete" 'Info'; return
    }
    if (-not (Confirm-Action "Hide selected mailboxes from GAL?")) { return }
    Invoke-Bulk -ActionName "Hide from GAL" -Users $users -Handler {
        param($u)
        Set-Mailbox -Identity $u -HiddenFromAddressListsEnabled:$true
    }
}

function Action-RemoveFromAllGroups {
    $users = Get-InputUsers
    if (-not $users.Count) { return }
    if (-not $Global:AppState.GraphConnected) { [System.Windows.MessageBox]::Show("Connect Graph first.", "Not connected", 'OK', 'Warning') | Out-Null; return }
    if ($Global:AppState.DryRun) {
        foreach ($u in $users) { Write-Log "[Dry-run] Remove $u from all groups" 'Info' }
        Show-Toast "Dry-run complete" 'Info'; return
    }
    if (-not (Confirm-Action "Remove selected users from ALL Security/M365 groups?")) { return }
    Invoke-Bulk -ActionName "Remove from all groups" -Users $users -Handler {
        param($u)
        $user = Resolve-User -Upn $u
        if (-not $user) { throw "User not found: $u" }
        $memberOf = Get-MgUserMemberOf -UserId $user.Id -All
        foreach ($m in $memberOf) {
            $otype = $m.AdditionalProperties['@odata.type']
            if ($otype -eq '#microsoft.graph.group') {
                $gid = $m.AdditionalProperties['id']
                if ($gid) {
                    try { Remove-MgGroupMemberByRef -GroupId $gid -DirectoryObjectId $user.Id } catch { Write-Log "Failed to remove ${u} from group ${gid}: $($_.Exception.Message)" 'Warning' }
                }
            }
        }
    }
}

function Action-RemoveFromAllDLs {
    $users = Get-InputUsers
    if (-not $users.Count) { return }
    if (-not $Global:AppState.ExchangeConnected) { [System.Windows.MessageBox]::Show("Connect Exchange first.", "Not connected", 'OK', 'Warning') | Out-Null; return }
    if ($Global:AppState.DryRun) {
        foreach ($u in $users) { Write-Log "[Dry-run] Remove $u from all DLs" 'Info' }
        Show-Toast "Dry-run complete" 'Info'; return
    }
    if (-not (Confirm-Action "Remove selected users from ALL Distribution Lists?")) { return }
    Invoke-Bulk -ActionName "Remove from all DLs" -Users $users -Handler {
        param($u)
        foreach ($dl in $Global:AppState.DlCache) {
            try { Remove-DistributionGroupMember -Identity $dl.Identity -Member $u -Confirm:$false } catch { }
        }
    }
}

function Action-CheckStatus {
    $users = Get-InputUsers
    if (-not $users.Count) { return }
    $Global:AppState.Results.Clear()
    Set-Loading $true
    try {
        $i = 0
        foreach ($u in $users) {
            $i++
            Show-Toast "Checking status ($i/$($users.Count)) for $u" 'Info'
            $row = Get-UserStatus -Upn $u
            $null = $Global:AppState.Results.Add($row)
            Start-Sleep -Milliseconds 150
        }
        $script:ResultsDataGrid.ItemsSource = $Global:AppState.Results
        Show-Toast "Status check completed" 'Success'
    } catch {
        Write-Log "Status check failed: $($_.Exception.Message)" 'Error'
        Show-Toast "Status check error" 'Error'
    } finally {
        Set-Loading $false
    }
}

function Export-ResultsCsv {
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Filter = "CSV files (*.csv)|*.csv"
    $dlg.FileName = "ServiceDeskUserResults_$(Get-Date -Format 'yyyyMMdd_HHmm').csv"
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $Global:AppState.Results | Export-Csv -Path $dlg.FileName -NoTypeInformation -Encoding UTF8
        Write-Log "Exported CSV to $($dlg.FileName)" 'Success'
        Show-Toast "Exported CSV" 'Success'
    }
}

function Export-ResultsJson {
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Filter = "JSON files (*.json)|*.json"
    $dlg.FileName = "ServiceDeskUserResults_$(Get-Date -Format 'yyyyMMdd_HHmm').json"
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $Global:AppState.Results | ConvertTo-Json -Depth 6 | Out-File -FilePath $dlg.FileName -Encoding UTF8
        Write-Log "Exported JSON to $($dlg.FileName)" 'Success'
        Show-Toast "Exported JSON" 'Success'
    }
}

$xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="ServiceDesk User Tool" Height="800" Width="1200" WindowStartupLocation="CenterScreen">
    <Grid Margin="10">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>

        <StackPanel Orientation="Horizontal" Grid.Row="0" Margin="0,0,0,8">
            <Button x:Name="ConnectGraphButton" Content="Connect Graph" Width="140" Margin="0,0,8,0"/>
            <Button x:Name="ConnectExchangeButton" Content="Connect Exchange" Width="160" Margin="0,0,8,0"/>
            <CheckBox x:Name="DryRunCheckBox" Content="Dry-run" Margin="0,0,8,0"/>
            <CheckBox x:Name="ContinueOnErrorCheckBox" Content="Continue on error" IsChecked="True"/>
            <ProgressBar x:Name="ProgressBar" Width="200" Height="16" Margin="16,0,0,0" Visibility="Collapsed"/>
            <TextBlock x:Name="StatusTextBlock" Margin="12,0,0,0" VerticalAlignment="Center"/>
        </StackPanel>

        <DockPanel Grid.Row="1" Margin="0,0,0,8">
            <StackPanel DockPanel.Dock="Left" Width="500" Margin="0,0,12,0">
                <TextBlock Text="Users input (one UPN/email per line)" FontWeight="Bold"/>
                <TextBox x:Name="UsersInputTextBox" AcceptsReturn="True" VerticalScrollBarVisibility="Auto" Height="160" TextWrapping="NoWrap"/>
                <StackPanel Orientation="Horizontal" Margin="0,6,0,0">
                    <RadioButton x:Name="ModeSingleRadio" Content="Single user" IsChecked="True" Margin="0,0,12,0"/>
                    <RadioButton x:Name="ModeBulkRadio" Content="Bulk (list)"/>
                </StackPanel>
                <WrapPanel Margin="0,8,0,0">
                    <Button x:Name="CheckStatusButton" Content="Check status" Width="140" Margin="0,0,8,0"/>
                    <Button x:Name="ExportCsvButton" Content="Export CSV" Width="120" Margin="0,0,8,0"/>
                    <Button x:Name="ExportJsonButton" Content="Export JSON" Width="120"/>
                </WrapPanel>
            </StackPanel>
            <TabControl DockPanel.Dock="Right">
                <TabItem Header="Groups &amp; DL">
                    <StackPanel Margin="8">
                        <TextBlock Text="Security/M365 Group" FontWeight="Bold"/>
                        <ComboBox x:Name="GroupsComboBox" IsEditable="True" Height="28"/>
                        <WrapPanel Margin="0,6,0,0">
                            <Button x:Name="AddToGroupButton" Content="Add to Group" Width="140" Margin="0,0,8,0"/>
                            <Button x:Name="RemoveFromGroupButton" Content="Remove from Group" Width="160"/>
                        </WrapPanel>
                        <Separator Margin="0,8,0,8"/>
                        <TextBlock Text="Distribution List (Exchange)" FontWeight="Bold"/>
                        <ComboBox x:Name="DLComboBox" IsEditable="True" Height="28"/>
                        <WrapPanel Margin="0,6,0,0">
                            <Button x:Name="AddToDLButton" Content="Add to DL" Width="120" Margin="0,0,8,0"/>
                            <Button x:Name="RemoveFromDLButton" Content="Remove from DL" Width="140"/>
                            <Button x:Name="RemoveFromAllDLsButton" Content="Remove from ALL DLs" Width="180" Margin="8,0,0,0"/>
                        </WrapPanel>
                    </StackPanel>
                </TabItem>
                <TabItem Header="Teams">
                    <StackPanel Margin="8">
                        <TextBlock Text="Team" FontWeight="Bold"/>
                        <ComboBox x:Name="TeamsComboBox" IsEditable="True" Height="28"/>
                        <WrapPanel Margin="0,6,0,0">
                            <Button x:Name="AddToTeamButton" Content="Add to Team" Width="120" Margin="0,0,8,0"/>
                            <Button x:Name="RemoveFromTeamButton" Content="Remove from Team" Width="140"/>
                        </WrapPanel>
                    </StackPanel>
                </TabItem>
                <TabItem Header="Licenses">
                    <StackPanel Margin="8">
                        <TextBlock Text="License SKU" FontWeight="Bold"/>
                        <ComboBox x:Name="LicenseComboBox" IsEditable="True" Height="28"/>
                        <WrapPanel Margin="0,6,0,0">
                            <Button x:Name="AssignLicenseButton" Content="Assign License" Width="140" Margin="0,0,8,0"/>
                            <Button x:Name="RemoveLicenseButton" Content="Remove License" Width="140"/>
                        </WrapPanel>
                    </StackPanel>
                </TabItem>
                <TabItem Header="User status">
                    <StackPanel Margin="8">
                        <WrapPanel>
                            <Button x:Name="DisableAccountButton" Content="Disable account" Width="140" Margin="0,0,8,0"/>
                            <Button x:Name="RevokeSessionsButton" Content="Revoke sessions" Width="140" Margin="0,0,8,0"/>
                            <Button x:Name="HideFromGalButton" Content="Hide from GAL" Width="140" Margin="0,0,8,0"/>
                            <Button x:Name="RemoveFromAllGroupsButton" Content="Remove from ALL Groups" Width="190"/>
                        </WrapPanel>
                    </StackPanel>
                </TabItem>
                <TabItem Header="Audit &amp; Logs">
                    <StackPanel Margin="8">
                        <TextBlock Text="Logs" FontWeight="Bold"/>
                        <TextBox x:Name="LogTextBox" IsReadOnly="True" AcceptsReturn="True" VerticalScrollBarVisibility="Auto" Height="140"/>
                    </StackPanel>
                </TabItem>
            </TabControl>
        </DockPanel>

        <DataGrid x:Name="ResultsDataGrid" Grid.Row="2" AutoGenerateColumns="False" IsReadOnly="True">
            <DataGrid.Columns>
                <DataGridTextColumn Header="UPN" Binding="{Binding UPN}" Width="200"/>
                <DataGridCheckBoxColumn Header="Enabled" Binding="{Binding Enabled}" Width="80"/>
                <DataGridTextColumn Header="Licenses" Binding="{Binding Licenses}" Width="200"/>
                <DataGridTextColumn Header="Group count" Binding="{Binding GroupCount}" Width="100"/>
                <DataGridTextColumn Header="DL count" Binding="{Binding DlCount}" Width="90"/>
                <DataGridTextColumn Header="Teams" Binding="{Binding TeamsCount}" Width="80"/>
                <DataGridTextColumn Header="Mailbox type" Binding="{Binding MailboxType}" Width="150"/>
                <DataGridTextColumn Header="Last password change" Binding="{Binding LastPasswordChange}" Width="180"/>
                <DataGridTextColumn Header="Result/Message" Binding="{Binding Message}" Width="*"/>
            </DataGrid.Columns>
        </DataGrid>

        <TextBlock Grid.Row="3" Text="Note: DL membership enumeration may be slow; use specific DL actions when possible." Foreground="Gray"/>
    </Grid>
</Window>
"@

$window = [Windows.Markup.XamlReader]::Parse($xaml)

$script:ConnectGraphButton        = $window.FindName('ConnectGraphButton')
$script:ConnectExchangeButton     = $window.FindName('ConnectExchangeButton')
$script:DryRunCheckBox            = $window.FindName('DryRunCheckBox')
$script:ContinueOnErrorCheckBox   = $window.FindName('ContinueOnErrorCheckBox')
$script:ProgressBar               = $window.FindName('ProgressBar')
$script:StatusTextBlock           = $window.FindName('StatusTextBlock')
$script:UsersInputTextBox         = $window.FindName('UsersInputTextBox')
$script:ModeSingleRadio           = $window.FindName('ModeSingleRadio')
$script:ModeBulkRadio             = $window.FindName('ModeBulkRadio')
$script:CheckStatusButton         = $window.FindName('CheckStatusButton')
$script:ExportCsvButton           = $window.FindName('ExportCsvButton')
$script:ExportJsonButton          = $window.FindName('ExportJsonButton')
$script:GroupsComboBox            = $window.FindName('GroupsComboBox')
$script:DLComboBox                = $window.FindName('DLComboBox')
$script:TeamsComboBox             = $window.FindName('TeamsComboBox')
$script:LicenseComboBox           = $window.FindName('LicenseComboBox')
$script:AddToGroupButton          = $window.FindName('AddToGroupButton')
$script:RemoveFromGroupButton     = $window.FindName('RemoveFromGroupButton')
$script:AddToDLButton             = $window.FindName('AddToDLButton')
$script:RemoveFromDLButton        = $window.FindName('RemoveFromDLButton')
$script:RemoveFromAllDLsButton    = $window.FindName('RemoveFromAllDLsButton')
$script:AddToTeamButton           = $window.FindName('AddToTeamButton')
$script:RemoveFromTeamButton      = $window.FindName('RemoveFromTeamButton')
$script:AssignLicenseButton       = $window.FindName('AssignLicenseButton')
$script:RemoveLicenseButton       = $window.FindName('RemoveLicenseButton')
$script:DisableAccountButton      = $window.FindName('DisableAccountButton')
$script:RevokeSessionsButton      = $window.FindName('RevokeSessionsButton')
$script:HideFromGalButton         = $window.FindName('HideFromGalButton')
$script:RemoveFromAllGroupsButton = $window.FindName('RemoveFromAllGroupsButton')
$script:LogTextBox                = $window.FindName('LogTextBox')
$script:ResultsDataGrid           = $window.FindName('ResultsDataGrid')

$window.Add_Loaded({ $script:ResultsDataGrid.ItemsSource = $Global:AppState.Results })

$script:ConnectGraphButton.Add_Click({ Connect-Graph })
$script:ConnectExchangeButton.Add_Click({ Connect-Exchange })
$script:DryRunCheckBox.Add_Checked({ $Global:AppState.DryRun = $true })
$script:DryRunCheckBox.Add_Unchecked({ $Global:AppState.DryRun = $false })
$script:ContinueOnErrorCheckBox.Add_Checked({ $Global:AppState.ContinueOnError = $true })
$script:ContinueOnErrorCheckBox.Add_Unchecked({ $Global:AppState.ContinueOnError = $false })
$script:CheckStatusButton.Add_Click({ Action-CheckStatus })
$script:ExportCsvButton.Add_Click({ Export-ResultsCsv })
$script:ExportJsonButton.Add_Click({ Export-ResultsJson })
$script:AddToGroupButton.Add_Click({ Action-AddToGroup })
$script:RemoveFromGroupButton.Add_Click({ Action-RemoveFromGroup })
$script:AddToDLButton.Add_Click({ Action-AddToDL })
$script:RemoveFromDLButton.Add_Click({ Action-RemoveFromDL })
$script:RemoveFromAllDLsButton.Add_Click({ Action-RemoveFromAllDLs })
$script:AddToTeamButton.Add_Click({ Action-AddToTeam })
$script:RemoveFromTeamButton.Add_Click({ Action-RemoveFromTeam })
$script:AssignLicenseButton.Add_Click({ Action-AssignLicense })
$script:RemoveLicenseButton.Add_Click({ Action-RemoveLicense })
$script:DisableAccountButton.Add_Click({ Action-DisableAccount })
$script:RevokeSessionsButton.Add_Click({ Action-RevokeSessions })
$script:HideFromGalButton.Add_Click({ Action-HideFromGal })

try { Set-StrictMode -Off } catch {}
[void]$window.ShowDialog()
try { Set-StrictMode -Version Latest } catch {}

