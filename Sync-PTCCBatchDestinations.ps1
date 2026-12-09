#Requires -Version 5.1

<#
.SYNOPSIS
    Writes every currently populated, valid DestinationUrl in a batch site URL sheet back into its
    original Batch*.csv shape, regardless of how that URL got there (automated reconciliation,
    manual research or a fresh site creation).

.DESCRIPTION
    Groups the -InputFile rows by their original ServerLabel / FolderName / BatchFile (the tagging a
    batch site URL export writes) and, for each group, writes a corrected batch file in the
    Batch/Source/Destination/SiteType/Title/SizeGB/Migrate/GroupId/GroupDisplayName shape ShareGate
    expects:

      - A row whose DestinationUrl looks like a real URL (starts with http) writes that URL into
        Destination.
      - A row whose DestinationUrl is blank, or still a manual note (does not start with http, for
        example "doesn't exist, needs to be created"), writes Destination as BLANK rather than the
        note text, because a note is not something ShareGate can consume. These rows are counted
        separately in the manifest, so you know which batches still have unresolved rows.

    Unlike an "updated batches" step that only rewrites a batch when something was resolved during
    that run, this script does not care what changed this run: it reflects whatever is in
    DestinationUrl right now, which is what you want after researching destinations by hand.

    READ-ONLY against SharePoint: no tenant connection is made. Writes LOCAL files only, never back
    onto the migration servers (BatchFile paths are often per-server paths this script has no
    session to). The manifest (SyncedBatchesManifest_<stamp>.csv: ServerLabel, FolderName,
    OriginalBatchFile, SyncedBatchPath, ...) is the input for Push-PTCCBatchesToServers.ps1, which
    puts the corrected files back on the servers.

.PARAMETER InputFile
    Path to the batch site URL sheet (.xlsx or .csv), ideally after a fresh destination-existence
    check. Required columns: ServerLabel, FolderName, BatchFile, Batch, SourceUrl, DestinationUrl,
    SiteType, Title, SizeGB, Migrate, GroupId, GroupDisplayName.

.PARAMETER OutputRoot
    Folder for the rewritten batch files and manifest. Default: the -InputFile folder plus
    \SyncedBatches.

.PARAMETER OnlyMigrateY
    When $true (default), only rows with Migrate = 'Y' are written into the corrected batches; rows
    with any other Migrate value are left out entirely (not written with a blank Destination).
    Pass -OnlyMigrateY $false to write every row.

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    .\Sync-PTCCBatchDestinations.ps1 -InputFile '.\BatchSiteURLs_20260101_110000_DEDUPED.xlsx'

    Writes <ServerLabel>_<FolderName>_<Batch>_SYNCED.csv files and a manifest to .\SyncedBatches.

.EXAMPLE
    .\Sync-PTCCBatchDestinations.ps1 -InputFile '.\BatchSiteURLs.csv' -OutputRoot 'D:\Work\Synced' -OnlyMigrateY $false

    Writes every row, whatever its Migrate value.

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 or PowerShell 7 (ImportExcel for .xlsx input)

    Changelog
    2.0.0 (2026-12-09) Restored and renamed from Sync-BatchDestinations.ps1 1.0.0 (ProteconCorp, LLC
                       naming); that file name had later been overwritten by an unrelated script.
                       Client-neutral: project line removed. Exit codes (0 synced, 1 a batch file
                       failed to write, 2 input error, 3 nothing synced). Batch files and manifest
                       written with one fixed column set; the manifest is written last, with no
                       entry for a batch file that failed to write. Input path resolved without
                       Resolve-Path; optional columns read safely under strict mode; output file
                       names made unique when two groups clean up to the same name. Strict mode,
                       -Version/-v, Write-Information/Write-Warning instead of Write-Host, named
                       parameters, labelled attribution block. Selection rules unchanged.
    1.0.0              Initial release.
#>

[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$InputFile,

    [Parameter(ParameterSetName = 'Run')]
    [string]$OutputRoot,

    [Parameter(ParameterSetName = 'Run')]
    [bool]$OnlyMigrateY = $true,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$ScriptName = 'Sync-PTCCBatchDestinations'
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

Write-PTCCLog -Message "$ScriptName v$ScriptVersion starting"

$InputFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($InputFile)
$inputDir = Split-Path -Path $InputFile -Parent
if (-not $OutputRoot) { $OutputRoot = Join-Path -Path $inputDir -ChildPath 'SyncedBatches' }
$OutputRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputRoot)

$csvParams = @{ Encoding = 'UTF8' }
if ($PSVersionTable.PSEdition -eq 'Desktop') { $csvParams['NoTypeInformation'] = $true }

$extension = [System.IO.Path]::GetExtension($InputFile).ToLowerInvariant()
try {
    if ($extension -eq '.xlsx') {
        if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
            Write-PTCCLog -Message 'ImportExcel module not found. Install with: Install-Module ImportExcel -Scope CurrentUser' -Level ERROR
            exit 2
        }
        Import-Module -Name ImportExcel -ErrorAction Stop
        $rows = @(Import-Excel -Path $InputFile)
    }
    else {
        $rows = @(Import-Csv -LiteralPath $InputFile)
    }
}
catch {
    Write-PTCCLog -Message "Failed to read -InputFile: $($_.Exception.Message)" -Level ERROR
    exit 2
}

if ($rows.Count -eq 0) {
    Write-PTCCLog -Message 'Input file has no rows.' -Level ERROR
    exit 2
}

$requiredColumns = @('ServerLabel', 'FolderName', 'BatchFile', 'Batch', 'SourceUrl', 'DestinationUrl', 'SiteType', 'Title', 'SizeGB', 'Migrate', 'GroupId', 'GroupDisplayName')
$presentColumns = @($rows[0].PSObject.Properties.Name)
$missingColumns = @($requiredColumns | Where-Object -FilterScript { $presentColumns -notcontains $_ })
if ($missingColumns.Count -gt 0) {
    Write-PTCCLog -Message "Input file is missing required column(s): $($missingColumns -join ', ')" -Level ERROR
    exit 2
}

if (-not (Test-Path -LiteralPath $OutputRoot)) { $null = New-Item -Path $OutputRoot -ItemType Directory -Force }

function Test-PTCCRealUrl {
    param([AllowEmptyString()][string]$Url)
    return [bool]($Url -and $Url.Trim().ToLowerInvariant().StartsWith('http'))
}

$groups = @($rows | Group-Object -Property ServerLabel, FolderName, BatchFile)
$manifest = New-Object -TypeName System.Collections.Generic.List[object]
$usedNames = New-Object -TypeName 'System.Collections.Generic.HashSet[string]' -ArgumentList ([System.StringComparer]::OrdinalIgnoreCase)
$totalResolved = 0
$totalUnresolved = 0
$totalSkippedMigrate = 0
$writeFailures = 0

foreach ($group in $groups) {
    $sample = $group.Group[0]
    $originalBatchFile = ([string]$sample.BatchFile).Trim()
    if (-not $originalBatchFile) {
        Write-PTCCLog -Message "Skipping a group with no BatchFile value (ServerLabel=$($sample.ServerLabel), FolderName=$($sample.FolderName))." -Level WARN
        continue
    }

    $rewrittenRows = New-Object -TypeName System.Collections.Generic.List[object]
    $resolvedInBatch = 0
    $unresolvedInBatch = 0
    $skippedInBatch = 0

    foreach ($row in $group.Group) {
        $migrateValue = ([string]$row.Migrate).Trim().ToUpperInvariant()
        if ($OnlyMigrateY -and $migrateValue -ne 'Y') {
            $skippedInBatch++
            continue
        }

        $destination = ([string]$row.DestinationUrl).Trim()
        if (Test-PTCCRealUrl -Url $destination) {
            $finalDestination = $destination
            $resolvedInBatch++
        }
        else {
            $finalDestination = ''
            $unresolvedInBatch++
        }

        $rewrittenRows.Add([PSCustomObject]@{
                Batch            = $row.Batch
                Source           = $row.SourceUrl
                Destination      = $finalDestination
                SiteType         = $row.SiteType
                Title            = $row.Title
                SizeGB           = $row.SizeGB
                Migrate          = $row.Migrate
                GroupId          = $row.GroupId
                GroupDisplayName = $row.GroupDisplayName
            })
    }
    $totalSkippedMigrate += $skippedInBatch

    if ($rewrittenRows.Count -eq 0) { continue }

    $leafName = [System.IO.Path]::GetFileNameWithoutExtension(($originalBatchFile -replace '\\', '/').Split('/')[-1])
    $safeServer = ([string]$sample.ServerLabel) -replace '[^A-Za-z0-9_-]', '_'
    $safeFolder = ([string]$sample.FolderName) -replace '[^A-Za-z0-9_-]', '_'
    $baseName = '{0}_{1}_{2}_SYNCED' -f $safeServer, $safeFolder, ($leafName -replace '[^A-Za-z0-9_-]', '_')
    $outName = "$baseName.csv"
    $suffix = 2
    while (-not $usedNames.Add($outName)) {
        $outName = '{0}_{1}.csv' -f $baseName, $suffix
        $suffix++
    }
    $outPath = Join-Path -Path $OutputRoot -ChildPath $outName

    try {
        $rewrittenRows | Export-Csv -LiteralPath $outPath @csvParams
    }
    catch {
        $writeFailures++
        Write-PTCCLog -Message "Failed to write synced batch for $originalBatchFile -- $($_.Exception.Message)" -Level ERROR
        continue
    }
    $totalResolved += $resolvedInBatch
    $totalUnresolved += $unresolvedInBatch
    $level = if ($unresolvedInBatch -gt 0) { 'INFO' } else { 'SUCCESS' }
    Write-PTCCLog -Message "Synced batch ($resolvedInBatch resolved, $unresolvedInBatch still unresolved of $($rewrittenRows.Count)): $outPath" -Level $level

    $manifest.Add([PSCustomObject]@{
            ServerLabel       = $sample.ServerLabel
            FolderName        = $sample.FolderName
            OriginalBatchFile = $originalBatchFile
            SyncedBatchPath   = $outPath
            RowCount          = $rewrittenRows.Count
            ResolvedRows      = $resolvedInBatch
            UnresolvedRows    = $unresolvedInBatch
            GeneratedDate     = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
        })
}

$manifestPath = ''
if ($manifest.Count -gt 0) {
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $manifestPath = Join-Path -Path $OutputRoot -ChildPath "SyncedBatchesManifest_$stamp.csv"
    try {
        $manifest | Export-Csv -LiteralPath $manifestPath @csvParams
    }
    catch {
        Write-PTCCLog -Message "Failed to write the manifest: $($_.Exception.Message)" -Level ERROR
        exit 1
    }
    Write-PTCCLog -Message "Manifest written: $manifestPath ($($manifest.Count) batch file(s) synced)" -Level SUCCESS
}
else {
    Write-PTCCLog -Message 'No batch files were synced.' -Level WARN
}

Write-PTCCLog -Message '=== SYNC SUMMARY ==='
Write-PTCCLog -Message ('Batch files written                           : {0}' -f $manifest.Count)
Write-PTCCLog -Message ('Rows with a real URL written to Destination   : {0}' -f $totalResolved)
Write-PTCCLog -Message ('Rows still unresolved (Destination left blank): {0}' -f $totalUnresolved)
Write-PTCCLog -Message ('Rows skipped (Migrate is not Y)               : {0}' -f $totalSkippedMigrate)
if ($writeFailures -gt 0) { Write-PTCCLog -Message ('Batch files that failed to write             : {0}' -f $writeFailures) -Level WARN }
Write-PTCCLog -Message 'Nothing was pushed back to the servers: these are LOCAL files only. Use the manifest with Push-PTCCBatchesToServers.ps1 for that step.'
Write-PTCCLog -Message "$ScriptName v$ScriptVersion complete."

if ($writeFailures -gt 0) { exit 1 }
if ($manifest.Count -eq 0) { exit 3 }
exit 0

# End of Script
