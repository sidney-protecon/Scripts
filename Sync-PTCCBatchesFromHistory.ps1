#Requires -Version 5.1

<#
.SYNOPSIS
    Cross-references a (possibly partial) ShareGate task history export against batch site URL data
    to find rows that already have a genuinely successful copy session, and keeps a PERSISTENT
    tracking log across runs so that re-running later against a fuller history (e.g. once more
    servers' ShareGate module is fixed) only evaluates what is actually new.

.DESCRIPTION
    WHY THIS EXISTS
    A ShareGate task history pull can fail on some servers (e.g. a stale
    ShareGate module/credential) while succeeding on others. Rather than
    waiting for every server to be fixed before doing anything, this script
    lets you act on whatever history IS available right now, while keeping
    an accurate, incremental record of what has been checked so nothing
    gets silently skipped or redundantly re-checked later.

    WORKFLOW
      1. Loads -TrackingLogFile if it already exists (from a prior run of
         this script) -- rows already marked AlreadyMigrated=True there are
         trusted as-is and never re-evaluated, so repeated runs never
         "forget" earlier findings.
      2. Loads -ShareGateHistoryFile and records which SERVERS it actually
         covers (its own Server column) -- this becomes part of the
         tracking log so you always know which servers have been checked
         as of which run.
      3. For every -BatchSiteURLs row NOT already marked done in the
         tracking log, checks whether its SourceUrl has a matching
         SourceAddress in the ShareGate history with a genuinely successful
         session: HasEnded=True, Successes >= -MinSuccesses, and (by
         default) Errors = 0 (relax with -AllowErrorsInSession).
      4. Newly-matched rows are added to the tracking log (SourceUrl,
         RemotePath, matched Server/SessionId/StartDate/Successes/Warnings/
         Errors, which ShareGateHistoryFile found it, and today's date) and
         merged back into an updated copy of -BatchSiteURLs with an
         AlreadyMigratedViaShareGate column you can use as informational
         context however fits your actual process -- this script does not
         decide what to do with that information for you.

    INCREMENTAL BY DESIGN
    Run this again later with a fuller ShareGate history (e.g. after fixing
    the remaining servers' ShareGate module) using the SAME
    -TrackingLogFile: previously-found rows are never re-evaluated or
    duplicated, and only genuinely new matches get added. The summary at
    the end always reports both "newly found this run" and "cumulative
    total found across all runs" so you can see exactly how much progress
    has been made and how much is still outstanding.

.PARAMETER BatchSiteURLs
    Path to your current working BatchSiteURLs .xlsx or .csv.

.PARAMETER ShareGateHistoryFile
    Path to a ShareGate_SPO_Teams_M365Groups_Tasks_<timestamp>.xlsx/.csv
    from Get-ShareGateMigrationTasks.ps1 -- partial (some servers failed)
    or complete, either works.

.PARAMETER TrackingLogFile
    Path to the persistent tracking log. Created on first run if it does
    not exist; loaded and appended to on subsequent runs. Default:
    same folder as -BatchSiteURLs, named ShareGateDedupeTracking.csv

.PARAMETER OutputRoot
    Folder for the updated BatchSiteURLs copy. Default: same folder as
    -BatchSiteURLs

.PARAMETER MinSuccesses
    Minimum Successes count for a ShareGate session to count as a genuine
    completed migration. Default: 1

.PARAMETER AllowErrorsInSession
    If set, a session with Errors > 0 can still count as done as long as
    Successes >= -MinSuccesses. Default: off (a session with any errors is
    NOT treated as fully done, and the row stays eligible for a normal
    migration attempt).


.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    .\Sync-PTCCBatchesFromHistory.ps1 -BatchSiteURLs '.\BatchSiteURLs_20260101_110000_DEDUPED.xlsx' -ShareGateHistoryFile '.\ShareGate_SPO_Teams_M365Groups_Tasks_2026-01-02_0900.xlsx'

.EXAMPLE
    # Later, once more servers are fixed, re-run against a fuller history
    # using the SAME tracking log -- only new matches get added
    .\Sync-PTCCBatchesFromHistory.ps1 -BatchSiteURLs '.\BatchSiteURLs.xlsx' -ShareGateHistoryFile '.\ShareGate_SPO_Teams_M365Groups_Tasks_2026-01-09_0900.xlsx' -TrackingLogFile '.\ShareGateDedupeTracking.csv'

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 or PowerShell 7 (ImportExcel for .xlsx inputs and output)

    READ-ONLY against SharePoint/ShareGate -- no tenant or ShareGate connection is made. This script
    only reads local files and writes local files. It never modifies Migrate, Destination, or any
    batch file, and never pushes anything back to a migration server -- see
    Push-PTCCBatchesToServers.ps1 for that step, using whatever your own process decides to do with
    the AlreadyMigratedViaShareGate column.

    Changelog
    2.0.0 (2026-12-09) Renamed from Sync-BatchesFromShareGateHistory.ps1 (ProteconCorp, LLC naming)
                       and made client-neutral: project line and the fixed "of 24" server count in the
                       summary removed. The tracking log is written with one fixed column set, so
                       entries from an older log no longer decide which columns newer entries keep.
                       Input paths resolved without Resolve-Path. Optional columns read safely under
                       strict mode. Strict mode, -Version/-v, Write-Information/Write-Warning instead
                       of Write-Host, named parameters, exit code 2 on input errors, labelled
                       attribution block. Matching rules unchanged.
    1.1.0              BREAKING: no longer touches Migrate or rewrites batch files at all; only adds
                       an AlreadyMigratedViaShareGate column for information (a process that re-reads
                       Migrate on later delta passes would otherwise silently skip the row on every
                       future pass). RemotePath added to the tracking log and annotated output.
    1.0.0              Initial release. Flipped Migrate to 'N' in a rewritten copy of each batch for
                       confirmed-done rows.
#>

[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$BatchSiteURLs,

    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ShareGateHistoryFile,

    [Parameter(ParameterSetName = 'Run')]
    [string]$TrackingLogFile,

    [Parameter(ParameterSetName = 'Run')]
    [string]$OutputRoot,

    [Parameter(ParameterSetName = 'Run')]
    [int]$MinSuccesses = 1,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$AllowErrorsInSession,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$ScriptName = 'Sync-PTCCBatchesFromHistory'
$ScriptVersion = '2.0.0'
if ($Version) {
    Write-Output "$ScriptName $ScriptVersion"
    return
}

function Write-PTCCLog {
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Message, [ValidateSet('INFO', 'WARN', 'ERROR', 'SUCCESS')][string]$Level = 'INFO')
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    if ($Level -eq 'WARN') { Write-Warning -Message $line } else { Write-Information -MessageData $line }
}

function Get-PTCCRowValue {
    param([AllowNull()][object]$Row, [Parameter(Mandatory)][string]$Column)
    if ($null -eq $Row) { return $null }
    if ($Row.PSObject.Properties.Name -contains $Column) { return $Row.$Column }
    return $null
}

Write-PTCCLog -Message "$ScriptName v$ScriptVersion starting"

$BatchSiteURLs = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($BatchSiteURLs)
$ShareGateHistoryFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ShareGateHistoryFile)
$batchDir = Split-Path -Path $BatchSiteURLs -Parent
if (-not $TrackingLogFile) { $TrackingLogFile = Join-Path -Path $batchDir -ChildPath 'ShareGateDedupeTracking.csv' }
$TrackingLogFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($TrackingLogFile)
if (-not $OutputRoot) { $OutputRoot = $batchDir }
$OutputRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputRoot)
if (-not (Test-Path -LiteralPath $OutputRoot)) { $null = New-Item -Path $OutputRoot -ItemType Directory -Force }

$csvParams = @{ Encoding = 'UTF8' }
if ($PSVersionTable.PSEdition -eq 'Desktop') { $csvParams['NoTypeInformation'] = $true }
$trackingColumns = @('SourceUrl', 'Title', 'ServerLabel', 'FolderName', 'BatchFile', 'RemotePath', 'MatchedServer', 'SessionId', 'StartDate', 'Successes', 'Warnings', 'Errors', 'SourceHistoryFile', 'DetectedDate')

function Import-PTCCTable {
    param([Parameter(Mandatory)][string]$Path)
    $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($extension -eq '.xlsx') {
        if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
            throw 'ImportExcel module not found. Install with: Install-Module ImportExcel -Scope CurrentUser'
        }
        Import-Module -Name ImportExcel -ErrorAction Stop
        return @(Import-Excel -Path $Path)
    }
    return @(Import-Csv -LiteralPath $Path)
}

function ConvertTo-NormalizedUrl {
    param([string]$Url)
    if (-not $Url) { return '' }
    return $Url.Trim().TrimEnd('/').ToLowerInvariant()
}

# ---------------------------------------------------------------------------
# LOAD (OR INITIALIZE) THE PERSISTENT TRACKING LOG
# ---------------------------------------------------------------------------
$trackingByUrl = @{}
if (Test-Path -LiteralPath $TrackingLogFile) {
    try {
        $priorRows = @(Import-Csv -LiteralPath $TrackingLogFile)
        foreach ($pr in $priorRows) {
            $key = ConvertTo-NormalizedUrl -Url ([string](Get-PTCCRowValue -Row $pr -Column 'SourceUrl'))
            if ($key) { $trackingByUrl[$key] = $pr }
        }
        Write-PTCCLog -Message "Loaded existing tracking log: $($priorRows.Count) row(s) already tracked from prior run(s)." -Level INFO
    }
    catch {
        Write-PTCCLog -Message "Could not read existing -TrackingLogFile, starting fresh: $_" -Level WARN
    }
}
else {
    Write-PTCCLog -Message 'No existing tracking log found -- starting fresh.' -Level INFO
}
$alreadyKnownCount = $trackingByUrl.Count

# ---------------------------------------------------------------------------
# LOAD SHAREGATE HISTORY
# ---------------------------------------------------------------------------
try {
    $historyRows = @(Import-PTCCTable -Path $ShareGateHistoryFile)
}
catch {
    Write-PTCCLog -Message "Failed to read -ShareGateHistoryFile: $($_.Exception.Message)" -Level ERROR
    exit 2
}
Write-PTCCLog -Message "Loaded $($historyRows.Count) ShareGate session row(s) from history file." -Level INFO
$serversCovered = @($historyRows | ForEach-Object -Process { [string](Get-PTCCRowValue -Row $_ -Column 'Server') } | Where-Object -FilterScript { $_ } | Sort-Object -Unique)
Write-PTCCLog -Message ("Servers covered in this history file: {0} -- {1}" -f $serversCovered.Count, ($serversCovered -join ', ')) -Level INFO
$historyByUrl = @{}
foreach ($h in $historyRows) {
    $key = ConvertTo-NormalizedUrl -Url ([string](Get-PTCCRowValue -Row $h -Column 'SourceAddress'))
    if (-not $key) { continue }
    if (-not $historyByUrl.ContainsKey($key)) { $historyByUrl[$key] = New-Object System.Collections.Generic.List[object] }
    $historyByUrl[$key].Add($h)
}

function Test-PTCCGenuineSuccess {
    param($Session, [int]$Minimum, [switch]$AllowErrors)
    $hasEnded = ([string](Get-PTCCRowValue -Row $Session -Column 'HasEnded')).Trim().ToLowerInvariant() -eq 'true'
    $successes = 0
    [void][int]::TryParse([string](Get-PTCCRowValue -Row $Session -Column 'Successes'), [ref]$successes)
    $errors = 0
    [void][int]::TryParse([string](Get-PTCCRowValue -Row $Session -Column 'Errors'), [ref]$errors)
    if (-not $hasEnded) { return $false }
    if ($successes -lt $Minimum) { return $false }
    if (-not $AllowErrors -and $errors -gt 0) { return $false }
    return $true
}

# ---------------------------------------------------------------------------
# LOAD BATCH SITE URLS
# ---------------------------------------------------------------------------
try {
    $siteRows = @(Import-PTCCTable -Path $BatchSiteURLs)
}
catch {
    Write-PTCCLog -Message "Failed to read -BatchSiteURLs: $($_.Exception.Message)" -Level ERROR
    exit 2
}
if ($siteRows.Count -eq 0 -or $siteRows[0].PSObject.Properties.Name -notcontains 'SourceUrl') {
    Write-PTCCLog -Message '-BatchSiteURLs has no rows or no SourceUrl column.' -Level ERROR
    exit 2
}
Write-PTCCLog -Message "Loaded $($siteRows.Count) row(s) from -BatchSiteURLs." -Level INFO
$hasRemotePath = $siteRows.Count -gt 0 -and $siteRows[0].PSObject.Properties.Name -contains 'RemotePath'
if (-not $hasRemotePath) {
    Write-PTCCLog -Message '-BatchSiteURLs has no RemotePath column -- tracking log will still work, but will not carry the exact original server path.' -Level WARN
}

# ---------------------------------------------------------------------------
# EVALUATE ROWS NOT ALREADY IN THE TRACKING LOG
# ---------------------------------------------------------------------------
$newlyFound = New-Object System.Collections.Generic.List[object]
$rowStatus = @{}   # normalized SourceUrl -> $true/$false (already migrated)

foreach ($r in $siteRows) {
    $key = ConvertTo-NormalizedUrl -Url ([string]$r.SourceUrl)
    if (-not $key) { continue }

    if ($trackingByUrl.ContainsKey($key)) {
        $rowStatus[$key] = $true
        continue
    }

    $candidates = @()
    if ($historyByUrl.ContainsKey($key)) { $candidates = $historyByUrl[$key] }
    $successSessions = @($candidates | Where-Object -FilterScript { Test-PTCCGenuineSuccess -Session $_ -Minimum $MinSuccesses -AllowErrors:$AllowErrorsInSession })

    if ($successSessions.Count -gt 0) {
        $best = $successSessions | Sort-Object -Property StartDate -Descending | Select-Object -First 1
        $rowStatus[$key] = $true
        $entry = [PSCustomObject]@{
            SourceUrl         = $r.SourceUrl
            Title             = Get-PTCCRowValue -Row $r -Column 'Title'
            ServerLabel       = Get-PTCCRowValue -Row $r -Column 'ServerLabel'
            FolderName        = Get-PTCCRowValue -Row $r -Column 'FolderName'
            BatchFile         = Get-PTCCRowValue -Row $r -Column 'BatchFile'
            RemotePath        = if ($hasRemotePath) { $r.RemotePath } else { '' }
            MatchedServer     = Get-PTCCRowValue -Row $best -Column 'Server'
            SessionId         = Get-PTCCRowValue -Row $best -Column 'SessionId'
            StartDate         = Get-PTCCRowValue -Row $best -Column 'StartDate'
            Successes         = Get-PTCCRowValue -Row $best -Column 'Successes'
            Warnings          = Get-PTCCRowValue -Row $best -Column 'Warnings'
            Errors            = Get-PTCCRowValue -Row $best -Column 'Errors'
            SourceHistoryFile = (Split-Path -Path $ShareGateHistoryFile -Leaf)
            DetectedDate      = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
        }
        $newlyFound.Add($entry)
        $trackingByUrl[$key] = $entry
    }
    else {
        $rowStatus[$key] = $false
    }
}

Write-PTCCLog -Message "Newly confirmed as already migrated this run: $($newlyFound.Count)" -Level SUCCESS
Write-PTCCLog -Message "Previously known (from tracking log): $alreadyKnownCount" -Level INFO
Write-PTCCLog -Message "Total confirmed already-migrated (cumulative): $($trackingByUrl.Count)" -Level SUCCESS
# ---------------------------------------------------------------------------
# SAVE UPDATED TRACKING LOG (append-safe -- never drops prior entries)
# ---------------------------------------------------------------------------
try {
    # One fixed column set: older log entries can lack the newer columns.
    $trackingByUrl.Values | Select-Object -Property $trackingColumns | Sort-Object -Property SourceUrl | Export-Csv -LiteralPath $TrackingLogFile @csvParams
    Write-PTCCLog -Message "Tracking log saved: $TrackingLogFile" -Level SUCCESS
}
catch {
    Write-PTCCLog -Message "Failed to save tracking log: $($_.Exception.Message)" -Level ERROR
    exit 1
}

# ---------------------------------------------------------------------------
# WRITE UPDATED BATCHSITEURLS COPY (adds AlreadyMigratedViaShareGate column
# ONLY -- Migrate, Destination, and every other column are left untouched.
# No batch file is rewritten by this script; with nothing left to change in
# the batch shape, that would just be a byte-identical copy.)
# ---------------------------------------------------------------------------
$updatedRows = New-Object System.Collections.Generic.List[object]
foreach ($r in $siteRows) {
    $key = ConvertTo-NormalizedUrl -Url ([string]$r.SourceUrl)
    $isDone = if ($rowStatus.ContainsKey($key)) { $rowStatus[$key] } else { $false }
    $clone = $r | Select-Object *, @{Name = 'AlreadyMigratedViaShareGate'; Expression = { $isDone } }
    $updatedRows.Add($clone)
}

$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$updatedPath = Join-Path -Path $OutputRoot -ChildPath "BatchSiteURLs_ShareGateAnnotated_$stamp.xlsx"
try {
    if (Get-Module -ListAvailable -Name ImportExcel) {
        Import-Module -Name ImportExcel -ErrorAction Stop
        $updatedRows | Export-Excel -Path $updatedPath -WorksheetName 'Sites' -AutoSize -FreezeTopRow -BoldTopRow -TableStyle Medium2
    }
    else {
        $updatedPath = [System.IO.Path]::ChangeExtension($updatedPath, '.csv')
        $updatedRows | Export-Csv -LiteralPath $updatedPath @csvParams
    }
    Write-PTCCLog -Message "Annotated BatchSiteURLs copy written: $updatedPath" -Level SUCCESS
}
catch {
    Write-PTCCLog -Message "Failed to write annotated BatchSiteURLs copy: $_" -Level WARN
}

Write-PTCCLog -Message '=== SUMMARY ===' -Level INFO
Write-PTCCLog -Message ("Servers covered by this history pull : {0}" -f $serversCovered.Count) -Level INFO
Write-PTCCLog -Message ("Newly confirmed done this run         : {0}" -f $newlyFound.Count) -Level SUCCESS
Write-PTCCLog -Message ("Cumulative confirmed done (all runs)  : {0}" -f $trackingByUrl.Count) -Level SUCCESS
Write-PTCCLog -Message 'Nothing was modified -- Migrate, Destination, and every batch file are untouched. This is informational tracking only.' -Level INFO
Write-PTCCLog -Message 'Re-run this same command later with a fuller ShareGate history and the SAME -TrackingLogFile to pick up only what is new.' -Level INFO
Write-PTCCLog -Message "$ScriptName v$ScriptVersion complete." -Level INFO
# End of Script