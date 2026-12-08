#Requires -Version 5.1

<#
.SYNOPSIS
    Cross-references Sharegate copy session status with Exchange migration batch
    progress across multiple servers for shared mailbox migrations.

.DESCRIPTION
    Queries active Sharegate copy sessions and correlates them with Exchange
    Online / on-premises migration batch and user status. Supports polling mode
    for live monitoring, and outputs results to the console (and optionally a
    CSV log file).

.PARAMETER ExchangeServers
    One or more Exchange server FQDNs to query. Omit to use the current
    session's implicit connection (e.g. Exchange Online via EXO v3 module).

.PARAMETER PollIntervalSeconds
    How often (in seconds) to refresh when -Loop is specified. Default: 60.

.PARAMETER Loop
    Continuously refresh the display until Ctrl+C is pressed.

.PARAMETER LogPath
    Optional path to a CSV file where each poll snapshot is appended.

.PARAMETER CredentialUser
    UPN / username used to create a PSCredential prompt for remote Exchange
    connections. Omit if already connected or using implicit auth.

.EXAMPLE
    # One-shot status check using current Exchange session
    .\Get-MigrationStatus.ps1

.EXAMPLE
    # Live polling, logging to CSV
    .\Get-MigrationStatus.ps1 -Loop -PollIntervalSeconds 30 -LogPath C:\Logs\migration.csv

.EXAMPLE
    # Target specific on-prem Exchange servers
    .\Get-MigrationStatus.ps1 -ExchangeServers "exch01.corp.local","exch02.corp.local" -Loop
#>

[CmdletBinding()]
param(
    [Parameter()]
    [string[]]$ExchangeServers,

    [Parameter()]
    [ValidateRange(10, 3600)]
    [int]$PollIntervalSeconds = 60,

    [Parameter()]
    [switch]$Loop,

    [Parameter()]
    [string]$LogPath,

    [Parameter()]
    [string]$CredentialUser
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Continue'

#region ── Helpers ────────────────────────────────────────────────────────────

function Write-Header {
    param([string]$Text)
    $line = '═' * 80
    Write-Host "`n$line" -ForegroundColor DarkCyan
    Write-Host "  $Text" -ForegroundColor Cyan
    Write-Host "$line" -ForegroundColor DarkCyan
}

function Write-SectionHeader {
    param([string]$Text)
    Write-Host "`n── $Text $('─' * (76 - $Text.Length))" -ForegroundColor DarkYellow
}

function Format-Pct {
    param([long]$Done, [long]$Total)
    if ($Total -le 0) { return 'N/A' }
    '{0:N1}%' -f (($Done / $Total) * 100)
}

function Get-ProgressBar {
    param([long]$Done, [long]$Total, [int]$Width = 20)
    if ($Total -le 0) { return '[' + ' ' * $Width + ']' }
    $filled = [math]::Round(($Done / $Total) * $Width)
    '[' + ('█' * $filled) + ('░' * ($Width - $filled)) + ']'
}

#endregion

#region ── Module checks ──────────────────────────────────────────────────────

function Assert-Module {
    param([string]$Name, [string]$InstallHint)
    if (-not (Get-Module -Name $Name -ListAvailable -ErrorAction SilentlyContinue)) {
        Write-Warning "Module '$Name' is not installed. $InstallHint"
        return $false
    }
    if (-not (Get-Module -Name $Name)) {
        try {
            Import-Module $Name -ErrorAction Stop
        }
        catch {
            Write-Warning "Failed to import module '$Name': $_"
            return $false
        }
    }
    return $true
}

$hasSharegate = Assert-Module -Name 'Sharegate' `
    -InstallHint 'Install from https://support.sharegate.com/hc/en-us/articles/115000401306'

$hasExchange = (
    (Assert-Module -Name 'ExchangeOnlineManagement' `
        -InstallHint "Install-Module ExchangeOnlineManagement") -or
    (Get-Command Get-MigrationBatch -ErrorAction SilentlyContinue)
)

if (-not $hasSharegate -and -not $hasExchange) {
    Write-Error 'Neither Sharegate nor an Exchange module is available. Exiting.'
    exit 1
}

#endregion

#region ── Exchange connection ────────────────────────────────────────────────

function Connect-ToExchange {
    param([string[]]$Servers, [string]$User)

    # Already have Get-MigrationBatch? Nothing to do.
    if (Get-Command Get-MigrationBatch -ErrorAction SilentlyContinue) {
        Write-Verbose 'Exchange cmdlets already available in session.'
        return @{ Type = 'Existing'; Sessions = @() }
    }

    $cred = $null
    if ($User) {
        $cred = Get-Credential -UserName $User -Message "Enter password for Exchange connection"
    }

    $sessions = @()

    if ($Servers) {
        foreach ($server in $Servers) {
            Write-Verbose "Connecting to Exchange server: $server"
            $splat = @{
                ConfigurationName = 'Microsoft.Exchange'
                ConnectionUri     = "http://$server/PowerShell/"
                Authentication    = 'Kerberos'
                ErrorAction       = 'Stop'
            }
            if ($cred) { $splat['Credential'] = $cred }
            try {
                $s = New-PSSession @splat
                Import-PSSession $s -DisableNameChecking -AllowClobber -ErrorAction Stop | Out-Null
                $sessions += $s
                Write-Verbose "Connected to $server"
            }
            catch {
                Write-Warning "Could not connect to $server : $_"
            }
        }
        return @{ Type = 'OnPrem'; Sessions = $sessions }
    }

    # Fall back to Exchange Online
    if (Get-Module ExchangeOnlineManagement -ListAvailable) {
        Write-Verbose 'Connecting to Exchange Online…'
        $eoSplat = @{ ShowProgress = $false; ShowBanner = $false }
        if ($cred) { $eoSplat['Credential'] = $cred }
        elseif ($User) { $eoSplat['UserPrincipalName'] = $User }
        Connect-ExchangeOnline @eoSplat
        return @{ Type = 'EXO'; Sessions = @() }
    }

    Write-Warning 'No Exchange servers specified and ExchangeOnlineManagement is not installed.'
    return @{ Type = 'None'; Sessions = @() }
}

#endregion

#region ── Data collection ────────────────────────────────────────────────────

function Get-SharegateSessions {
    if (-not $hasSharegate) { return @() }

    try {
        $all = Get-CopySession -ErrorAction Stop
        return $all
    }
    catch {
        Write-Warning "Get-CopySession failed: $_"
        return @()
    }
}

function Get-ExchangeMigrationStatus {
    if (-not (Get-Command Get-MigrationBatch -ErrorAction SilentlyContinue)) {
        return @{ Batches = @(); Users = @() }
    }

    $batches = @()
    $users   = @()

    try {
        $batches = @(Get-MigrationBatch -ErrorAction Stop |
            Select-Object Identity, Status, TotalCount, SyncedCount, FinalizedCount,
                          FailedCount, StartDateTime, LastSyncedDateTime,
                          @{ N='PercentComplete'; E={ Format-Pct $_.SyncedCount $_.TotalCount } })
    }
    catch {
        Write-Warning "Get-MigrationBatch failed: $_"
    }

    # Get per-user detail for active batches only
    $activeBatches = $batches | Where-Object { $_.Status -in 'Syncing','InProgress','Completing' }
    foreach ($batch in $activeBatches) {
        try {
            $batchUsers = @(Get-MigrationUser -BatchId $batch.Identity -ErrorAction Stop |
                Select-Object Identity, Status, TotalItemCount, SyncedItemCount,
                              SkippedItemCount, FailedItemCount,
                              @{ N='BatchId'; E={ $batch.Identity } },
                              @{ N='Pct'; E={ Format-Pct $_.SyncedItemCount $_.TotalItemCount } })
            $users += $batchUsers
        }
        catch {
            Write-Warning "Get-MigrationUser for batch '$($batch.Identity)' failed: $_"
        }
    }

    return @{ Batches = $batches; Users = $users }
}

#endregion

#region ── Display ────────────────────────────────────────────────────────────

function Show-SharegateSessions {
    param([object[]]$Sessions)

    Write-SectionHeader 'SHAREGATE – Active Copy Sessions'

    $running = @($Sessions | Where-Object { $_.Status -eq 'Running' })

    if ($running.Count -eq 0) {
        Write-Host '  (no running Sharegate sessions found)' -ForegroundColor DarkGray
        return
    }

    foreach ($s in $running) {
        $pct  = Format-Pct  $s.ItemsCopied $s.ItemsTotal
        $bar  = Get-ProgressBar $s.ItemsCopied $s.ItemsTotal
        $elapsed = if ($s.StartTime) { (Get-Date) - $s.StartTime } else { $null }
        $elapsedStr = if ($elapsed) { '{0:hh\:mm\:ss}' -f $elapsed } else { 'N/A' }

        Write-Host ("  Session : {0}" -f $s.SessionId)         -ForegroundColor White
        Write-Host ("  Source  : {0}" -f $s.Source)
        Write-Host ("  Dest    : {0}" -f $s.Destination)
        Write-Host ("  Progress: {0} {1} ({2}/{3} items)" -f $bar, $pct, $s.ItemsCopied, $s.ItemsTotal)
        Write-Host ("  Elapsed : {0}  |  Errors: {1}" -f $elapsedStr, $s.ErrorCount)
        Write-Host ''
    }

    # Summary line
    $other = @($Sessions | Where-Object { $_.Status -ne 'Running' })
    Write-Host ("  Running: {0}  |  Completed/Other: {1}" -f $running.Count, $other.Count) `
        -ForegroundColor DarkCyan
}

function Show-ExchangeStatus {
    param([hashtable]$Data)

    Write-SectionHeader 'EXCHANGE – Migration Batches'

    if ($Data.Batches.Count -eq 0) {
        Write-Host '  (no migration batches found, or Exchange not connected)' -ForegroundColor DarkGray
        return
    }

    # Colour-code by status
    foreach ($b in ($Data.Batches | Sort-Object Status)) {
        $colour = switch ($b.Status) {
            'Syncing'     { 'Green' }
            'InProgress'  { 'Green' }
            'Completing'  { 'Yellow' }
            'Completed'   { 'DarkGray' }
            'Failed'      { 'Red' }
            'Stopped'     { 'DarkYellow' }
            default       { 'White' }
        }
        $bar = Get-ProgressBar $b.SyncedCount $b.TotalCount
        Write-Host ("  [{0,-12}] {1,-40} {2} {3}" -f $b.Status, $b.Identity, $bar, $b.PercentComplete) `
            -ForegroundColor $colour
        Write-Host ("               Total:{0}  Synced:{1}  Finalized:{2}  Failed:{3}  Last:{4}" -f `
            $b.TotalCount, $b.SyncedCount, $b.FinalizedCount, $b.FailedCount,
            $(if ($b.LastSyncedDateTime) { $b.LastSyncedDateTime.ToString('HH:mm:ss') } else { 'N/A' }))
        Write-Host ''
    }

    # Per-user detail for active batches
    if ($Data.Users.Count -gt 0) {
        Write-SectionHeader 'EXCHANGE – Per-Mailbox Detail (Active Batches)'

        $Data.Users | Sort-Object BatchId, Status | ForEach-Object {
            $uColour = switch ($_.Status) {
                'Synced'     { 'Green' }
                'InProgress' { 'Cyan' }
                'Failed'     { 'Red' }
                'Corrupted'  { 'Magenta' }
                default      { 'White' }
            }
            Write-Host ("  [{0,-12}] {1,-45} {2,6}  Synced:{3}/{4}  Skip:{5}  Fail:{6}" -f `
                $_.Status, $_.Identity, $_.Pct,
                $_.SyncedItemCount, $_.TotalItemCount,
                $_.SkippedItemCount, $_.FailedItemCount) -ForegroundColor $uColour
        }
    }
}

function Export-SnapshotToCsv {
    param(
        [object[]]$SgSessions,
        [hashtable]$ExData,
        [string]$Path
    )

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $rows = @()

    foreach ($s in $SgSessions) {
        $rows += [PSCustomObject]@{
            Timestamp      = $timestamp
            Source         = 'Sharegate'
            Identity       = $s.SessionId
            Status         = $s.Status
            SyncedItems    = $s.ItemsCopied
            TotalItems     = $s.ItemsTotal
            FailedItems    = $s.ErrorCount
            PctComplete    = Format-Pct $s.ItemsCopied $s.ItemsTotal
            BatchId        = ''
            LastSync       = $s.StartTime
        }
    }

    foreach ($b in $ExData.Batches) {
        $rows += [PSCustomObject]@{
            Timestamp      = $timestamp
            Source         = 'Exchange-Batch'
            Identity       = $b.Identity
            Status         = $b.Status
            SyncedItems    = $b.SyncedCount
            TotalItems     = $b.TotalCount
            FailedItems    = $b.FailedCount
            PctComplete    = $b.PercentComplete
            BatchId        = $b.Identity
            LastSync       = $b.LastSyncedDateTime
        }
    }

    foreach ($u in $ExData.Users) {
        $rows += [PSCustomObject]@{
            Timestamp      = $timestamp
            Source         = 'Exchange-Mailbox'
            Identity       = $u.Identity
            Status         = $u.Status
            SyncedItems    = $u.SyncedItemCount
            TotalItems     = $u.TotalItemCount
            FailedItems    = $u.FailedItemCount
            PctComplete    = $u.Pct
            BatchId        = $u.BatchId
            LastSync       = ''
        }
    }

    if ($rows.Count -gt 0) {
        $rows | Export-Csv -Path $Path -Append -NoTypeInformation -Encoding UTF8
    }
}

#endregion

#region ── Main ───────────────────────────────────────────────────────────────

# Connect Exchange once before the loop
$exchInfo = Connect-ToExchange -Servers $ExchangeServers -User $CredentialUser

try {
    do {
        Clear-Host
        Write-Header "Migration Status Dashboard  –  $(Get-Date -Format 'ddd dd-MMM-yyyy  HH:mm:ss')"

        # Collect
        $sgSessions = Get-SharegateSessions
        $exData     = Get-ExchangeMigrationStatus

        # Display
        Show-SharegateSessions -Sessions $sgSessions
        Show-ExchangeStatus    -Data $exData

        # Log
        if ($LogPath) {
            Export-SnapshotToCsv -SgSessions $sgSessions -ExData $exData -Path $LogPath
            Write-Host "`n  [LOG] Snapshot appended → $LogPath" -ForegroundColor DarkGray
        }

        if ($Loop) {
            Write-Host ("`n  Next refresh in {0}s  |  Press Ctrl+C to stop." -f $PollIntervalSeconds) `
                -ForegroundColor DarkGray
            Start-Sleep -Seconds $PollIntervalSeconds
        }

    } while ($Loop)
}
finally {
    # Clean up any on-prem PSSession we created
    foreach ($s in $exchInfo.Sessions) {
        try { Remove-PSSession $s -ErrorAction SilentlyContinue } catch {}
    }
    if ($exchInfo.Type -eq 'EXO') {
        try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch {}
    }
}

#endregion