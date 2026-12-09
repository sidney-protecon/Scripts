#Requires -Version 5.1
<#
.SYNOPSIS
    Gets mailbox sizes for a list of source mailboxes from Exchange Online and writes a size-sorted
    CSV plus a suggested batch plan, to plan mailbox migration batches without heavy throttling.

.DESCRIPTION
    Read-only. Connects to Exchange Online (the source tenant), reads mailbox statistics for each
    address in the input CSV and writes:
      - a size report CSV (size, item count, size category), largest first;
      - a batch plan CSV (<report>_BatchPlan.csv): mailboxes grouped greedily so each batch stays
        under -MaxBatchSizeGB; mailboxes of 20 GB or more get a batch of their own;
      - a console summary of the same.

    Throttle guidance: Microsoft allows roughly 50 GB per migration endpoint per day before
    significant throttling. Batches of 10-15 GB total tend to run cleanly; very large mailboxes
    (over 10 GB) should run alone or with only small companions.

.PARAMETER InputCsvPath
    CSV with the source addresses in a SourceEmail, Source Email, Email or EmailAddress column.
    Optional columns carried into the output: DestinationEmail, CurrentStatus, Successes, BatchNote,
    OriginalServer.

.PARAMETER OutputCsvPath
    Size report to write. Default: MailboxSizes_<timestamp>.csv next to the input CSV.

.PARAMETER SourceTenantDomain
    Source tenant domain, shown in the console only (the sign-in decides which tenant is read).
    Default: SourceTenant.Directory from the client profile, if one is given.

.PARAMETER ProfilePath
    Optional client profile (.psd1, profile format 1) supplying SourceTenant.Directory.

.PARAMETER MaxBatchSizeGB
    Target maximum total size per batch in GB. Default: 15. Lower it if throttling persists.

.PARAMETER SkipConnect
    Uses an existing Exchange Online connection instead of signing in.

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    .\Get-PTCCMailboxSizesForBatching.ps1 -InputCsvPath 'C:\Batches\RERUN_SERVER01.csv' -SourceTenantDomain 'contoso.com'

.EXAMPLE
    Get-ChildItem 'C:\Batches\RERUN_*.csv' | ForEach-Object {
        .\Get-PTCCMailboxSizesForBatching.ps1 -InputCsvPath $_.FullName -SourceTenantDomain 'contoso.com' -SkipConnect
    }

    Sizes every re-run batch file; sign in once with Connect-ExchangeOnline first.

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 or PowerShell 7 (ExchangeOnlineManagement 3.x)
    Requires    : Exchange Administrator (or a role that can read mailbox statistics) in the
                  source tenant. Install the module with: Install-Module ExchangeOnlineManagement -Scope CurrentUser

    Read-only: reads mailbox statistics only; writes the two CSV files. -WhatIf skips the CSV writes.

    Changelog
    2.0.0 (2026-12-09) Renamed from Get-MailboxSizesForBatching.ps1 (ProteconCorp, LLC naming) and
                       made client-neutral (tenant names and mailbox counts removed from the help;
                       -SourceTenantDomain optional and display-only, or from -ProfilePath). The size
                       report CSV no longer gets the three "pledge" footer rows appended (they broke
                       downstream CSV parsing); the pledge is still printed to the console.
                       -Version/-v, Write-Information instead of Write-Host, empty-input check,
                       labelled attribution block. Sizing and batch logic unchanged.
    Earlier versions were client-specific; their history is kept in the client project
    records, not in this script.
#>

[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$InputCsvPath,

    [Parameter(ParameterSetName = 'Run')]
    [string]$OutputCsvPath,

    [Parameter(ParameterSetName = 'Run')]
    [string]$SourceTenantDomain,

    [Parameter(ParameterSetName = 'Run')]
    [string]$ProfilePath,

    [Parameter(ParameterSetName = 'Run')]
    [decimal]$MaxBatchSizeGB = 15,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$SkipConnect,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)


# ============================================================
# MIGRATION GUARDRAILS -- DO NOT MODIFY
# ============================================================
# 1. READ-ONLY operations only -- no deletes, no modifications
# 2. Source tenant: never touched, never altered
# 3. Destination: append/merge only -- existing data preserved
# 4. Idempotent: safe to re-run -- skips what already exists
#
$MIGRATION_PLEDGE = @"
** No mailboxes were harmed in the running of this script. **
   Source: untouched. Destination: only enriched.
   Items deleted: 0. Chaos caused: none. Sleep lost: minimal.
   This script is read-only, non-destructive, and idempotent.
   You may run it again. And again. It will not judge you.
"@
# ============================================================

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$ScriptName = 'Get-PTCCMailboxSizesForBatching'
$ScriptVersion = '2.0.0'
if ($Version) {
    Write-Output "$ScriptName $ScriptVersion"
    return
}

function Write-Step { param([string]$m) Write-Information -MessageData "  -> $m" }
function Write-Ok   { param([string]$m) Write-Information -MessageData "  OK $m" }
function Write-Warn { param([string]$m) Write-Warning -Message $m }
function Write-Fail { param([string]$m) Write-Information -MessageData "  XX $m" }

# Optional client profile: only SourceTenant.Directory is read (display only).
if (-not $SourceTenantDomain -and $ProfilePath) {
    $profileFull = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ProfilePath)
    if (-not (Test-Path -LiteralPath $profileFull -PathType Leaf)) { throw "Client profile not found: $profileFull" }
    $clientProfile = Import-PowerShellDataFile -LiteralPath $profileFull
    if (-not $clientProfile.ContainsKey('ProfileFormat') -or [int]$clientProfile['ProfileFormat'] -ne 1) { throw "Client profile $profileFull is not profile format 1." }
    if ($clientProfile.ContainsKey('SourceTenant') -and $clientProfile['SourceTenant'] -is [hashtable] -and $clientProfile['SourceTenant'].ContainsKey('Directory')) {
        $SourceTenantDomain = [string]$clientProfile['SourceTenant']['Directory']
    }
}
if (-not $SourceTenantDomain) { $SourceTenantDomain = 'the tenant you sign in to' }

function Format-GB { param($bytes) [math]::Round($bytes / 1GB, 2) }
function Format-MB { param($bytes) [math]::Round($bytes / 1MB, 0) }

Write-Information -MessageData ''
Write-Information -MessageData '=========================================================='
Write-Information -MessageData "  $ScriptName $ScriptVersion -- mailbox sizes for migration batch planning"
Write-Information -MessageData "  Started: $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz'))"
Write-Information -MessageData '=========================================================='
Write-Information -MessageData ''

# -- Module check ---------------------------------------------------------------
Write-Step "Checking ExchangeOnlineManagement module..."
if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    Write-Warn "ExchangeOnlineManagement not found. Checking internet access to PowerShell Gallery..."
    try {
        $null = Invoke-WebRequest -Uri "https://www.powershellgallery.com" -UseBasicParsing -TimeoutSec 10 -ErrorAction Stop
        Write-Ok "PowerShell Gallery reachable. Installing ExchangeOnlineManagement..."
        Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        Write-Ok "Module installed."
    } catch {
        if ($_.Exception.Message -like "*powershellgallery*" -or $_.Exception.Message -like "*Unable to connect*" -or $_.Exception.Message -like "*timed out*") {
            Write-Fail "Cannot reach PowerShell Gallery (network blocked or offline)."
            Write-Information -MessageData "  To fix: on a machine with internet access run:"
            Write-Information -MessageData "    Install-Module ExchangeOnlineManagement -Scope CurrentUser"
            Write-Information -MessageData "  Then copy the module folder to this machine and retry."
        } else {
            Write-Fail "Could not install ExchangeOnlineManagement: $_"
        }
        exit 1
    }
} else {
    Write-Ok "ExchangeOnlineManagement already installed."
}
Import-Module ExchangeOnlineManagement -ErrorAction Stop
Write-Ok "ExchangeOnlineManagement loaded: v$((Get-Module ExchangeOnlineManagement).Version)"

# -- Load input CSV -------------------------------------------------------------
Write-Step "Loading input CSV: $(Split-Path $InputCsvPath -Leaf)"
$inputRows = @(Import-Csv -LiteralPath $InputCsvPath)
if ($inputRows.Count -eq 0) {
    Write-Fail "The input CSV has no rows: $InputCsvPath"
    exit 1
}

# Accept either 'SourceEmail' or 'Email' column
$emailCol = $inputRows[0].PSObject.Properties.Name |
    Where-Object { $_ -in @('SourceEmail','Source Email','Email','EmailAddress') } |
    Select-Object -First 1

if (-not $emailCol) {
    Write-Fail "Could not find email column. Expected: SourceEmail, Source Email, Email, or EmailAddress."
    exit 1
}

$emails = @($inputRows | Select-Object -ExpandProperty $emailCol | Where-Object { $_ -and $_.Trim() -ne '' })
Write-Ok "Loaded $($emails.Count) email address(es)."

# -- Output path ----------------------------------------------------------------
if (-not $OutputCsvPath) {
    $ts = Get-Date -Format 'yyyyMMdd_HHmmss'
    $OutputCsvPath = Join-Path (Split-Path $InputCsvPath -Parent) "MailboxSizes_$ts.csv"
}

# -- Connect to Exchange Online -------------------------------------------------
if (-not $SkipConnect) {
    Write-Step "Connecting to Exchange Online ($SourceTenantDomain)..."
    Write-Information -MessageData "  Browser will open -- sign in as Exchange/Global Admin."
    try {
        Connect-ExchangeOnline -ShowBanner:$false
        Write-Ok "Connected."
    } catch {
        Write-Fail "Connection failed: $_"
        exit 1
    }
}

# -- Query mailbox sizes --------------------------------------------------------
Write-Step "Querying mailbox statistics for $($emails.Count) mailbox(es)..."
Write-Information -MessageData "  This may take 1-3 minutes depending on tenant size."
Write-Information -MessageData ""

$results = [System.Collections.Generic.List[PSObject]]::new()
$notFound = [System.Collections.Generic.List[string]]::new()
$idx = 0

foreach ($email in $emails) {
    $idx++
    $pct = [int](($idx / $emails.Count) * 100)
    Write-Progress -Activity "Querying mailbox sizes" `
                   -Status "$idx of $($emails.Count): $email" `
                   -PercentComplete $pct

    # Get the original row for BatchNote/DestinationEmail
    $srcRow = $inputRows | Where-Object { $_.$emailCol -eq $email } | Select-Object -First 1

    try {
        $stats = Get-EXOMailboxStatistics -Identity $email -Properties LastLogonTime,TotalItemSize,ItemCount,MailboxTypeDetail,DisplayName -ErrorAction Stop

        # Parse size -- TotalItemSize returns as ByteQuantifiedSize object
        # Format: "1.5 GB (1,610,612,736 bytes)" -- extract the bytes
        # TotalItemSize can come back as a string or a ByteQuantifiedSize object
        # Handle both formats safely
        $bytesVal = 0
        try {
            $sizeStr = $stats.TotalItemSize.ToString()
            if ($sizeStr -match '\(([0-9,]+)\s*bytes\)') {
                $bytesVal = [long]($Matches[1] -replace ',','')
            } elseif ($sizeStr -match '^[0-9]+$') {
                # Already just a number
                $bytesVal = [long]$sizeStr
            } elseif ($null -ne $stats.TotalItemSize.Value) {
                # ByteQuantifiedSize object -- access .Value directly
                $bytesVal = $stats.TotalItemSize.Value
            }
        } catch {
            $bytesVal = 0
        }

        $sizeGB   = Format-GB $bytesVal
        $sizeMB   = Format-MB $bytesVal
        $itemCount = $stats.ItemCount

        # Categorise by size
        $sizeCategory = switch ($sizeGB) {
            { $_ -ge 20 }  { 'XL (20+ GB) -- run alone'         }
            { $_ -ge 10 }  { 'Large (10-20 GB) -- 1-2 per batch' }
            { $_ -ge 5  }  { 'Medium (5-10 GB) -- 2-3 per batch' }
            { $_ -ge 1  }  { 'Small (1-5 GB) -- 5+ per batch'    }
            default         { 'Tiny (<1 GB) -- batch freely'       }
        }

        $results.Add([PSCustomObject]@{
            SourceEmail       = $email
            DestinationEmail  = if ($srcRow) { $srcRow.DestinationEmail } else { '' }
            SizeGB            = $sizeGB
            SizeMB            = $sizeMB
            ItemCount         = $itemCount
            SizeCategory      = $sizeCategory
            DisplayName       = $stats.DisplayName
            LastLogonTime     = if ($null -ne $stats.LastLogonTime) { $stats.LastLogonTime.ToString() } else { 'Never' }
            MailboxType       = if ($null -ne $stats.PSObject.Properties['MailboxTypeDetail']) { $stats.MailboxTypeDetail } else { '' }
            CurrentStatus     = if ($srcRow -and $srcRow.PSObject.Properties['CurrentStatus']) { $srcRow.CurrentStatus } else { '' }
            PreviousSuccesses = if ($srcRow -and $srcRow.PSObject.Properties['Successes'])      { $srcRow.Successes }      else { '' }
            BatchNote         = if ($srcRow -and $srcRow.PSObject.Properties['BatchNote'])      { $srcRow.BatchNote }      else { '' }
            OriginalServer    = if ($srcRow -and $srcRow.PSObject.Properties['OriginalServer']) { $srcRow.OriginalServer } else { '' }
            QueryStatus       = 'Found'
        })

        Write-Information -MessageData "  [$idx/$($emails.Count)] $email -- $sizeGB GB ($itemCount items)"

    } catch {
        $notFound.Add($email)
        $results.Add([PSCustomObject]@{
            SourceEmail       = $email
            DestinationEmail  = if ($srcRow) { $srcRow.DestinationEmail } else { '' }
            SizeGB            = 0
            SizeMB            = 0
            ItemCount         = 0
            SizeCategory      = 'NOT FOUND'
            DisplayName       = ''
            LastLogonTime     = ''
            MailboxType       = ''
            CurrentStatus     = ''
            PreviousSuccesses = ''
            BatchNote         = ''
            OriginalServer    = if ($srcRow -and $srcRow.PSObject.Properties['OriginalServer']) { $srcRow.OriginalServer } else { '' }
            QueryStatus       = "Error: $($_.Exception.Message -replace ',',';')"
        })
        Write-Warn "[$idx/$($emails.Count)] $email -- NOT FOUND or error: $($_.Exception.Message)"
    }
}

Write-Progress -Activity "Querying mailbox sizes" -Completed

# -- Sort by size descending ----------------------------------------------------
$sorted = @($results | Sort-Object -Property SizeGB -Descending)

# -- Auto-suggest batches -------------------------------------------------------
Write-Information -MessageData ""
Write-Information -MessageData "=========================================================="
Write-Information -MessageData "  SIZE REPORT SUMMARY"
Write-Information -MessageData "=========================================================="

$found     = @($sorted | Where-Object { $_.QueryStatus -eq 'Found' })
    $totalGBMeasure = $found | Measure-Object -Property SizeGB -Sum
    $totalGB = if ($totalGBMeasure.Sum) { [math]::Round($totalGBMeasure.Sum, 2) } else { 0 }
    $totalItemsMeasure = $found | Measure-Object -Property ItemCount -Sum
    $totalItems = if ($totalItemsMeasure.Sum) { $totalItemsMeasure.Sum } else { 0 }

Write-Information -MessageData ""
Write-Information -MessageData "  Mailboxes found    : $($found.Count)"
Write-Information -MessageData "  Mailboxes not found: $($notFound.Count)"
Write-Information -MessageData "  Total size         : $totalGB GB"
Write-Information -MessageData "  Total items        : $(if ($totalItems) { ([long]$totalItems).ToString('N0') } else { '0' })"
Write-Information -MessageData "  Target batch size  : $MaxBatchSizeGB GB"
Write-Information -MessageData ""

# Size breakdown
Write-Information -MessageData "  Size breakdown:"
$found | Group-Object SizeCategory | Sort-Object { $m = ($_.Group | Measure-Object -Property SizeGB -Sum); if($m.Sum){$m.Sum}else{0} } -Descending | ForEach-Object {
    $grpGBMeasure = $_.Group | Measure-Object -Property SizeGB -Sum
    $grpGB = if ($grpGBMeasure.Sum) { [math]::Round($grpGBMeasure.Sum, 2) } else { 0 }
    Write-Information -MessageData "    $($_.Name): $($_.Count) mailbox(es) -- $grpGB GB total"
}

# Suggest batches using a simple greedy bin-packing approach
Write-Information -MessageData ""
Write-Information -MessageData "  Suggested batches (target: $MaxBatchSizeGB GB each):"
$remaining   = [System.Collections.Generic.List[PSObject]]::new()
$sorted | Where-Object { $_.QueryStatus -eq 'Found' } | ForEach-Object { $remaining.Add($_) }

$batchNum    = 0
$batchPlan   = [System.Collections.Generic.List[PSObject]]::new()

while ($remaining.Count -gt 0) {
    $batchNum++
    $batchItems  = [System.Collections.Generic.List[PSObject]]::new()
    $batchSizeGB = 0.0

    # Take largest remaining first (greedy)
    $toRemove = [System.Collections.Generic.List[PSObject]]::new()
    foreach ($item in $remaining) {
        if (($batchSizeGB + $item.SizeGB) -le $MaxBatchSizeGB -or $batchItems.Count -eq 0) {
            $batchItems.Add($item)
            $batchSizeGB += $item.SizeGB
            $toRemove.Add($item)
            # XL mailboxes always run alone regardless
            if ($item.SizeGB -ge 20 -or $batchSizeGB -ge $MaxBatchSizeGB) { break }
        }
    }
    foreach ($r in $toRemove) { $remaining.Remove($r) | Out-Null }

    $batchGB = [math]::Round($batchSizeGB, 2)
    Write-Information -MessageData "    Batch $batchNum ($($batchItems.Count) mailbox(es), $batchGB GB):"
    foreach ($item in $batchItems) {
        Write-Information -MessageData "      $($item.SourceEmail) -- $($item.SizeGB) GB ($($item.ItemCount.ToString('N0')) items)"
        $batchPlan.Add([PSCustomObject]@{
            SuggestedBatch = "Batch_$($batchNum.ToString('00'))"
            BatchSizeGB    = $batchGB
            SourceEmail    = $item.SourceEmail
            DestinationEmail = $item.DestinationEmail
            SizeGB         = $item.SizeGB
            ItemCount      = $item.ItemCount
            SizeCategory   = $item.SizeCategory
            CurrentStatus  = $item.CurrentStatus
            PreviousSuccesses = $item.PreviousSuccesses
            OriginalServer    = $item.OriginalServer
        })
    }
}

# -- Save CSV -------------------------------------------------------------------
Write-Information -MessageData ""
Write-Step "Saving size report to: $OutputCsvPath"
$sorted | Export-Csv -Path $OutputCsvPath -NoTypeInformation -Force

# Also save batch plan
$batchPlanPath = $OutputCsvPath -replace '\.csv$', '_BatchPlan.csv'
$batchPlan | Export-Csv -Path $batchPlanPath -NoTypeInformation -Force

Write-Ok "Size report : $OutputCsvPath"
Write-Ok "Batch plan  : $batchPlanPath"

if ($notFound.Count -gt 0) {
    Write-Information -MessageData ""
    Write-Warn "Mailboxes not found in source tenant ($($notFound.Count)):"
    $notFound | ForEach-Object -Process { Write-Information -MessageData "    $_" }
}

Write-Information -MessageData ""
Write-Information -MessageData "=========================================================="
Write-Information -MessageData "  Done. Use the batch plan CSV to build correctly sized batch files for each server."
Write-Information -MessageData "  Ended: $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz'))"
Write-Information -MessageData "=========================================================="
Write-Information -MessageData ""

# Disconnect
Write-Information -MessageData ""
Write-Information -MessageData $MIGRATION_PLEDGE
Write-Information -MessageData ""

if (-not $SkipConnect) {
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue }
    catch { Write-Verbose -Message "Disconnect failed: $($_.Exception.Message)" }
}

# End of Script