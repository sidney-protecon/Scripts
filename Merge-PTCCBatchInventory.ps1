#Requires -Version 5.1

<#
.SYNOPSIS
    Scans a batch snapshot folder (one collection or all of them), reads every row of every
    Batch*.csv, tags each row with where it came from, and produces a deduplicated master
    inventory with the same column headers as the original batch files.

.DESCRIPTION
    Read-only against the snapshot folder. Companion to the batch collection step (for example
    Sync-PTCCMigrationBatches.ps1 -Mode Collect), which leaves a complete snapshot of every
    Batch*.csv under <CentralRoot>\<CollectionId>\... each time it runs, so the same site
    accumulates copies across snapshots and folder types. This script:

      1. Finds every collection folder (named yyyyMMdd_HHmmss) under -CentralRoot, or just the one
         named by -CollectionId, and recurses into each for Batch*.csv.
      2. Reads every row of every file. Each row is tagged with ServerLabel, FolderType,
         FolderName, CollectionId and the source file, derived from the file's position under
         <CentralRoot>\<CollectionId>\<ServerLabel>\<FolderType>\<FolderName>\.
      3. Writes ALL tagged rows, untouched, to an "AllRows_Tagged" sheet/CSV for audit.
      4. Groups rows by normalized Source URL (trimmed, trailing slash removed, case-insensitive)
         and keeps one row per group for the "Deduped" sheet/CSV:
           - a row with a non-blank Destination (already migrated) wins over a blank one;
           - ties go to the newest CollectionId (most recent snapshot).
         Rows with a blank Source stay in AllRows_Tagged but are left out of the grouping.
      5. The Deduped output uses the SAME headers as the batch files (Batch, Source, Destination,
         SiteType, Title, SizeGB, Migrate, GroupId, GroupDisplayName), plus DuplicateCount,
         ServersSeenOn and MigratedStatus for traceability.

.PARAMETER CentralRoot
    Root snapshot folder (the one holding the yyyyMMdd_HHmmss collection folders). Default:
    Paths.BatchSyncRoot from -ProfilePath; required otherwise.

.PARAMETER CollectionId
    Optional. Restricts the scan to one collection folder (for example "20260101_120000").
    Default: every collection folder under -CentralRoot.

.PARAMETER OutputRoot
    Where to write the report. Default: <CentralRoot>\Reports (created if missing).

.PARAMETER ProfilePath
    Optional client profile (.psd1, profile format 1) that supplies Paths.BatchSyncRoot. A
    parameter on the command line wins over the profile.

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    .\Merge-PTCCBatchInventory.ps1 -CentralRoot 'D:\Migration\BatchSync'

    Dedupes across every collection ever taken.

.EXAMPLE
    .\Merge-PTCCBatchInventory.ps1 -ProfilePath 'C:\Data\Contoso\ClientProfile.psd1' -CollectionId '20260101_120000'

    Dedupes within one collection.

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 or PowerShell 7 (ImportExcel optional; CSV reports always written)

    Read-only: never changes anything under -CentralRoot; only writes the report files under
    -OutputRoot.

    Changelog
    2.0.0 (2026-12-09) Renamed from Merge-DedupedBatchInventory.ps1 (ProteconCorp, LLC naming) and made
                       client-neutral: -CentralRoot is required or comes from a client profile
                       (Paths.BatchSyncRoot) instead of a client server account's folder; project
                       line removed. Bug fixes: a Batch*.csv directly under
                       <ServerLabel>\<FolderType>\ got its FolderName from a reversed range (the
                       file name and folder type joined backwards); now 'Unknown'. "Duplicate rows
                       collapsed" counted blank-Source rows as duplicates; now only rows with a
                       Source. Unused Export-ReportFile helper removed. Exit codes (0 written, 2
                       input error, 3 no rows), strict mode, -Version/-v, Write-Information/
                       Write-Warning instead of Write-Host, named parameters, labelled attribution
                       block. Report file names and dedup rules unchanged.
    1.0.0              Initial release.
#>

[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(ParameterSetName = 'Run')]
    [string]$CentralRoot,

    [Parameter(ParameterSetName = 'Run')]
    [ValidatePattern('^(\d{8}_\d{6})?$')]
    [string]$CollectionId = '',

    [Parameter(ParameterSetName = 'Run')]
    [string]$OutputRoot = '',

    [Parameter(ParameterSetName = 'Run')]
    [string]$ProfilePath,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (-not $PSBoundParameters.ContainsKey('InformationAction')) { $InformationPreference = 'Continue' }

$ScriptName = 'Merge-PTCCBatchInventory'
$ScriptVersion = '2.0.0'
if ($Version) {
    Write-Output "$ScriptName $ScriptVersion"
    return
}

#region PTCC client profile block 1.0.0 (identical in every PTCC script; source: Scripts\Common\PTCC.ClientProfile.ps1)
function Import-PTCCClientProfile {
    <#
    .SYNOPSIS
        Loads a ProteconCorp client profile (.psd1 data file) and checks its format.
    .DESCRIPTION
        A client profile holds everything client-specific (tenant, accounts, prefixes, paths), so the
        script itself names no client. Returns the profile as a hashtable. Fails closed when the file
        is missing, is not a data file, or is not profile format 1.
    #>
    [CmdletBinding()]
    [OutputType([hashtable])]
    param([Parameter(Mandatory)] [string]$Path)
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    if (-not (Test-Path -LiteralPath $full -PathType Leaf)) { throw "Client profile not found: $full" }
    $data = Import-PowerShellDataFile -LiteralPath $full
    if (-not $data.ContainsKey('ProfileFormat') -or [int]$data['ProfileFormat'] -ne 1) {
        throw "Client profile $full is not profile format 1 (ProfileFormat = 1 is required)."
    }
    foreach ($key in @('ClientName', 'ClientCode')) {
        if (-not $data.ContainsKey($key) -or [string]::IsNullOrWhiteSpace([string]$data[$key])) {
            throw "Client profile $full has no $key."
        }
    }
    $data['ProfilePath'] = $full
    return $data
}

function Get-PTCCProfileValue {
    <#
    .SYNOPSIS
        Reads one value from a client profile by dotted name (for example 'Tenant.AdminUrl').
    .DESCRIPTION
        Environment variables in string values (%USERPROFILE%) are expanded. With -Required, a missing
        or empty value stops the script with a message naming the parameter that can be passed instead.
        With -Pattern, the value must match (the same check the parameter's validation would apply).
    #>
    [CmdletBinding()]
    param(
        [AllowNull()] [hashtable]$ClientProfile,
        [Parameter(Mandatory)] [string]$Name,
        [string]$ParameterName,
        [string]$Pattern,
        [switch]$Required,
        [AllowNull()] [object]$Default
    )
    $value = $null
    if ($null -ne $ClientProfile) {
        $node = $ClientProfile
        foreach ($part in $Name.Split('.')) {
            if ($node -is [System.Collections.IDictionary] -and $node.Contains($part)) { $node = $node[$part] }
            else { $node = $null; break }
        }
        $value = $node
    }
    if ($value -is [string]) { $value = [Environment]::ExpandEnvironmentVariables($value) }
    $isEmpty = ($null -eq $value) -or (($value -is [string]) -and [string]::IsNullOrWhiteSpace($value)) -or (($value -is [array]) -and $value.Count -eq 0)
    if ($isEmpty) {
        if ($PSBoundParameters.ContainsKey('Default')) { return $Default }
        if ($Required) {
            $hint = $(if ($ParameterName) { "Pass -$ParameterName, or " } else { '' })
            throw ($hint + "set $Name in the client profile (-ProfilePath).")
        }
        return $null
    }
    if ($Pattern) {
        foreach ($item in @($value)) {
            if ([string]$item -notmatch $Pattern) { throw "Client profile value $Name ('$item') does not match the expected format." }
        }
    }
    return $value
}
#endregion PTCC client profile block

function Write-PTCCLog {
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Message, [ValidateSet('INFO', 'WARN', 'ERROR', 'SUCCESS')][string]$Level = 'INFO')
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    if ($Level -eq 'WARN') { Write-Warning -Message $line } else { Write-Information -MessageData $line }
}

$StandardColumns = @('Batch', 'Source', 'Destination', 'SiteType', 'Title', 'SizeGB', 'Migrate', 'GroupId', 'GroupDisplayName')
$csvParams = @{ Encoding = 'UTF8' }
if ($PSVersionTable.PSEdition -eq 'Desktop') { $csvParams['NoTypeInformation'] = $true }

Write-PTCCLog -Message "$ScriptName v$ScriptVersion starting."

$clientProfile = $null
if ($ProfilePath) { $clientProfile = Import-PTCCClientProfile -Path $ProfilePath }
if (-not $CentralRoot) {
    $CentralRoot = [string](Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Paths.BatchSyncRoot' -Required -ParameterName 'CentralRoot')
}
$CentralRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($CentralRoot).TrimEnd('\', '/')
if (-not (Test-Path -LiteralPath $CentralRoot -PathType Container)) {
    Write-PTCCLog -Message "CentralRoot not found: $CentralRoot" -Level ERROR
    exit 2
}

if (-not $OutputRoot) { $OutputRoot = Join-Path -Path $CentralRoot -ChildPath 'Reports' }
$OutputRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputRoot)
if (-not (Test-Path -LiteralPath $OutputRoot)) { $null = New-Item -Path $OutputRoot -ItemType Directory -Force }

# ---------------------------------------------------------------------------
# DETERMINE COLLECTION FOLDERS TO SCAN
# ---------------------------------------------------------------------------
if ($CollectionId) {
    $collectionFolders = @(Get-Item -LiteralPath (Join-Path -Path $CentralRoot -ChildPath $CollectionId) -ErrorAction SilentlyContinue | Where-Object -FilterScript { $_.PSIsContainer })
    if ($collectionFolders.Count -eq 0) {
        Write-PTCCLog -Message "CollectionId not found: $CollectionId" -Level ERROR
        exit 2
    }
}
else {
    $collectionFolders = @(Get-ChildItem -LiteralPath $CentralRoot -Directory -ErrorAction SilentlyContinue |
            Where-Object -FilterScript { $_.Name -match '^\d{8}_\d{6}$' })
}

if ($collectionFolders.Count -eq 0) {
    Write-PTCCLog -Message 'No collection folders (yyyyMMdd_HHmmss) found to scan.' -Level ERROR
    exit 2
}
Write-PTCCLog -Message "Scanning $($collectionFolders.Count) collection folder(s): $(@($collectionFolders | ForEach-Object -Process { $_.Name }) -join ', ')"

# ---------------------------------------------------------------------------
# READ + TAG EVERY ROW OF EVERY Batch*.csv
# ---------------------------------------------------------------------------
$allRows = New-Object -TypeName System.Collections.Generic.List[object]
$filesRead = 0
$filesSkipped = 0
$blankSourceRows = 0

foreach ($colFolder in $collectionFolders) {
    $colId = $colFolder.Name
    $batchFiles = @(Get-ChildItem -LiteralPath $colFolder.FullName -Recurse -File -ErrorAction SilentlyContinue |
            Where-Object -FilterScript { $_.Name -like 'Batch*.csv' } | Sort-Object -Property FullName)

    foreach ($bf in $batchFiles) {
        # <CollectionId>\<ServerLabel>\<FolderType>\<FolderName...>\Batch*.csv
        $relPath = $bf.FullName.Substring($colFolder.FullName.Length).TrimStart('\', '/')
        $parts = @($relPath -split '[\\/]')
        $dirParts = @($parts | Select-Object -First ($parts.Count - 1))
        $serverLabel = if ($dirParts.Count -ge 1) { $dirParts[0] } else { 'Unknown' }
        $folderType = if ($dirParts.Count -ge 2) { $dirParts[1] } else { 'Unknown' }
        $folderName = if ($dirParts.Count -ge 3) { ($dirParts[2..($dirParts.Count - 1)] -join '\') } else { 'Unknown' }

        try {
            $rows = @(Import-Csv -LiteralPath $bf.FullName -ErrorAction Stop)
        }
        catch {
            Write-PTCCLog -Message "Could not read $($bf.FullName) -- skipping: $($_.Exception.Message)" -Level WARN
            $filesSkipped++
            continue
        }

        if ($rows.Count -eq 0) { continue }

        $header = @($rows[0].PSObject.Properties.Name)
        if (-not ($header -contains 'Source')) {
            Write-PTCCLog -Message "$($bf.FullName) has no 'Source' column -- skipping." -Level WARN
            $filesSkipped++
            continue
        }

        foreach ($r in $rows) {
            $srcRaw = ([string]$r.Source).Trim()
            if ($srcRaw -eq '') { $blankSourceRows++ }

            $tagged = [ordered]@{}
            foreach ($col in $StandardColumns) {
                $tagged[$col] = if ($header -contains $col) { [string]$r.$col } else { '' }
            }
            $tagged['NormalizedSource'] = $srcRaw.TrimEnd('/').ToLowerInvariant()
            $tagged['ServerLabel']      = $serverLabel
            $tagged['FolderType']       = $folderType
            $tagged['FolderName']       = $folderName
            $tagged['CollectionId']     = $colId
            $tagged['SourceFile']       = $bf.FullName

            $allRows.Add([PSCustomObject]$tagged)
        }
        $filesRead++
    }
}

Write-PTCCLog -Message "Read $filesRead file(s) ($filesSkipped skipped), $($allRows.Count) total row(s), $blankSourceRows with a blank Source."
if ($allRows.Count -eq 0) {
    Write-PTCCLog -Message 'No rows found -- nothing to export.' -Level WARN
    exit 3
}

# ---------------------------------------------------------------------------
# EXPORT ALL ROWS (TAGGED, UNTOUCHED)
# ---------------------------------------------------------------------------
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$allRowsData = @($allRows | Select-Object -Property ($StandardColumns + @('ServerLabel', 'FolderType', 'FolderName', 'CollectionId', 'SourceFile')))

$xlsxPath = Join-Path -Path $OutputRoot -ChildPath "DedupedBatchInventory_$stamp.xlsx"
$csvAllPath = Join-Path -Path $OutputRoot -ChildPath "DedupedBatchInventory_${stamp}_AllRows.csv"
$csvDedupPath = Join-Path -Path $OutputRoot -ChildPath "DedupedBatchInventory_${stamp}_Deduped.csv"

$allRowsData | Export-Csv -LiteralPath $csvAllPath @csvParams

# ---------------------------------------------------------------------------
# DEDUPE BY NORMALIZED SOURCE
# ---------------------------------------------------------------------------
$rowsWithSource = @($allRows | Where-Object -FilterScript { $_.NormalizedSource -ne '' })
$groups = @($rowsWithSource | Group-Object -Property NormalizedSource)

$deduped = New-Object -TypeName System.Collections.Generic.List[object]

foreach ($g in $groups) {
    $best = $g.Group | Sort-Object -Property @(
        @{ Expression = { if (([string]$_.Destination).Trim() -ne '') { 1 } else { 0 } }; Descending = $true },
        @{ Expression = { $_.CollectionId }; Descending = $true }
    ) | Select-Object -First 1

    $migratedStatus = if (@($g.Group | Where-Object -FilterScript { ([string]$_.Destination).Trim() -ne '' }).Count -gt 0) { 'Migrated' } else { 'Not Yet Migrated' }
    $serversSeenOn = (@($g.Group | ForEach-Object -Process { $_.ServerLabel }) | Sort-Object -Unique) -join ';'

    $row = [ordered]@{}
    foreach ($col in $StandardColumns) { $row[$col] = $best.$col }
    $row['DuplicateCount'] = $g.Count
    $row['ServersSeenOn']  = $serversSeenOn
    $row['MigratedStatus'] = $migratedStatus

    $deduped.Add([PSCustomObject]$row)
}

$deduped = @($deduped | Sort-Object -Property Source)
$deduped | Export-Csv -LiteralPath $csvDedupPath @csvParams

# ---------------------------------------------------------------------------
# EXCEL (BOTH SHEETS) WITH CSV FALLBACK ALREADY WRITTEN ABOVE
# ---------------------------------------------------------------------------
$xlsxSaved = $null
if (Get-Module -ListAvailable -Name ImportExcel) {
    try {
        Import-Module -Name ImportExcel -ErrorAction Stop
        $allRowsData | Export-Excel -Path $xlsxPath -WorksheetName 'AllRows_Tagged' -AutoSize -FreezeTopRow -BoldTopRow -TableStyle Medium2
        $deduped | Export-Excel -Path $xlsxPath -WorksheetName 'Deduped' -AutoSize -FreezeTopRow -BoldTopRow -TableStyle Medium6
        $xlsxSaved = $xlsxPath
    }
    catch {
        Write-PTCCLog -Message "Excel export failed, CSV reports are still available: $($_.Exception.Message)" -Level WARN
    }
}
else {
    Write-PTCCLog -Message 'ImportExcel module not installed -- reports saved as CSV only.' -Level WARN
}

# ---------------------------------------------------------------------------
# SUMMARY
# ---------------------------------------------------------------------------
$migratedCount = @($deduped | Where-Object -FilterScript { $_.MigratedStatus -eq 'Migrated' }).Count
$notMigratedCount = @($deduped | Where-Object -FilterScript { $_.MigratedStatus -eq 'Not Yet Migrated' }).Count
$collapsedCount = $rowsWithSource.Count - $deduped.Count

Write-PTCCLog -Message '=== SUMMARY ==='
Write-PTCCLog -Message ("Files read              : {0}" -f $filesRead)
Write-PTCCLog -Message ("Total rows read         : {0}" -f $allRows.Count)
Write-PTCCLog -Message ("Blank-Source rows       : {0} (excluded from dedup)" -f $blankSourceRows)
Write-PTCCLog -Message ("Unique sites (deduped)  : {0}" -f $deduped.Count) -Level SUCCESS
Write-PTCCLog -Message ("Duplicate rows collapsed: {0}" -f $collapsedCount) -Level SUCCESS
Write-PTCCLog -Message ("Migrated                : {0}" -f $migratedCount)
Write-PTCCLog -Message ("Not Yet Migrated        : {0}" -f $notMigratedCount)
if ($xlsxSaved) { Write-PTCCLog -Message "Excel report  : $xlsxSaved" }
Write-PTCCLog -Message "AllRows CSV   : $csvAllPath"
Write-PTCCLog -Message "Deduped CSV   : $csvDedupPath"
Write-PTCCLog -Message "$ScriptName v$ScriptVersion complete."
exit 0

# End of Script