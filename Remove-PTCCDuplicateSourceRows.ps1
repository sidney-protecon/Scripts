#Requires -Version 5.1

<#
.SYNOPSIS
    Deduplicates a batch site URL export (or any table with SourceUrl/GroupId columns), collapsing
    rows that are literally the same Team/site harvested twice -- from two different servers, or
    listed in two different batch folders -- down to one row each, while leaving genuinely
    different sites that merely share a Title untouched.

.DESCRIPTION
    A batch site URL harvest does NOT deduplicate anything -- it harvests
    every row from every Batch*.csv on every server it is pointed at, with
    no awareness that the same Team might be listed in more than one
    server's batch folder. If the same Team was assigned to (or discovered
    from) two different servers, both copies land in the harvested output
    as separate rows. This script is the deliberate, separate pass that
    catches and collapses that.

    THE RELIABLE SIGNAL: exact SourceUrl and/or exact GroupId
    A Title alone is not proof of duplication -- many real, genuinely
    different Teams share a casual name ("Test Team", "Training", "RMA").
    Only an EXACT match on SourceUrl (case-insensitive, trailing-slash-
    normalized) or GroupId (a Microsoft 365 Group's object ID, when
    present) proves two rows are literally the same Team. Rows are grouped
    into clusters using both signals (a shared SourceUrl links two rows,
    and separately a shared GroupId links two rows -- either is enough).

    CHOOSING WHICH ROW TO KEEP PER CLUSTER
    When a cluster has more than one row, one is kept and the rest are
    dropped, using this priority order:
      1. If DestinationUrl is populated, prefer a value that looks like a
         real URL (starts with http) AND contains no characters a real SPO
         URL cannot legally have (/, \, |, &, (, ), {, }, ~, #, %, *, <, >,
         ?, :, ;, ", '). Two rows can appear to "conflict" on DestinationUrl
         when they are actually the SAME site represented with special
         characters handled differently (e.g. "Lorena/Diana" vs
         "LorenaDiana") -- the properly-stripped version is preferred.
      2. Otherwise prefer a real URL over a manually-typed note (e.g.
         "doesn't exist... needs to be created") over blank.
      3. Otherwise prefer whichever row has GroupId populated.
      4. Otherwise keep whichever row was encountered first.
    This means manual research already recorded in DestinationUrl is never
    silently discarded by deduplication -- the more complete/useful row
    always wins.

    OUTPUT
      1. A deduplicated copy of -InputFile (same columns, duplicate rows
         removed) -- ready to keep working from. Written as an Excel workbook
         (sheet Sites); with an -OutputFile ending in .csv, the sheets are written
         as CSV files instead (<name>.csv, <name>_DedupAudit.csv,
         <name>_SameTitleDifferentSite.csv).
      2. A DedupAudit sheet in the SAME workbook: every row that was part
         of a cluster, marked KEPT or DROPPED, so you can verify any
         judgment call before trusting it.
      3. (if -ReportCoincidentalTitles is used) A separate
         SameTitleDifferentSite report listing rows that share a Title but
         have different SourceUrl/GroupId -- informational only, these are
         NOT duplicates and are never removed.

.PARAMETER InputFile
    Path to the .xlsx or .csv to deduplicate (a batch site URL export, with
    or without site-existence columns appended -- both work;
    only SourceUrl and GroupId are required, DestinationUrl is used for
    keeper selection if present).

.PARAMETER OutputFile
    Path for the deduplicated output. Default: same folder/name as
    -InputFile with "_DEDUPED.xlsx" appended. -InputFile is never modified.

.PARAMETER ReportCoincidentalTitles
    Also produce a SameTitleDifferentSite sheet listing rows that share a
    Title but are NOT true duplicates (different SourceUrl and GroupId).
    Informational only -- these rows are never removed. Off by default to
    keep the output focused; turn on when you want the fuller picture.

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    .\Remove-PTCCDuplicateSourceRows.ps1 -InputFile '.\BatchSiteURLs_20260101_090000.xlsx'

.EXAMPLE
    .\Remove-PTCCDuplicateSourceRows.ps1 -InputFile '.\BatchSiteURLs_20260101_090000.xlsx' -ReportCoincidentalTitles

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 or PowerShell 7 (ImportExcel module)

    Read-only against SharePoint/ShareGate -- no connection is made at all. This script only reads
    and writes local files.

    Changelog
    2.0.0 (2026-12-09) Renamed from Remove-DuplicateSourceRows.ps1 (ProteconCorp, LLC naming) and
                       made client-neutral (project line removed). Fix: a .csv input defaulted to a
                       _DEDUPED.csv path but was written by Export-Excel, giving an Excel file with
                       a .csv name; the default output is now _DEDUPED.xlsx, and an explicit .csv
                       -OutputFile writes real CSV files. Optional columns (Title, ServerLabel,
                       FolderName, Batch, DestinationUrl) are read safely, so files without them
                       work under strict mode. Fix: the illegal-character keeper rule tested the
                       whole URL, and every real URL contains ':' and '/', so it never chose the
                       properly stripped destination; it now tests only the site name after
                       /sites/ or /teams/. Strict mode, -Version/-v, Write-Information/
                       Write-Warning instead of Write-Host, named parameters, exit code 2 on input
                       errors, labelled attribution block. Clustering unchanged.
    Earlier versions were client-specific; their history is kept in the client project
    records, not in this script.
#>

[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$InputFile,

    [Parameter(ParameterSetName = 'Run')]
    [string]$OutputFile,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$ReportCoincidentalTitles,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$ScriptName = 'Remove-PTCCDuplicateSourceRows'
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

$InputFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($InputFile)
$inputDir = Split-Path -Path $InputFile -Parent
$inputBase = [System.IO.Path]::GetFileNameWithoutExtension($InputFile)
if (-not $OutputFile) { $OutputFile = Join-Path -Path $inputDir -ChildPath "${inputBase}_DEDUPED.xlsx" }
$OutputFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputFile)
$outputAsCsv = ([System.IO.Path]::GetExtension($OutputFile).ToLowerInvariant() -eq '.csv')

if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-PTCCLog -Message 'ImportExcel module not found. Install with: Install-Module ImportExcel -Scope CurrentUser' -Level ERROR
    exit 2
}
Import-Module -Name ImportExcel -ErrorAction Stop

$ext = [System.IO.Path]::GetExtension($InputFile).ToLower()
try {
    if ($ext -eq '.xlsx') {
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
    Write-PTCCLog -Message 'Input file has no rows.' -Level WARN
    exit 2
}
Write-PTCCLog -Message "Loaded $($rows.Count) row(s) from input file." -Level INFO
$requiredCols = @('SourceUrl', 'GroupId')
$missingCols = @($requiredCols | Where-Object -FilterScript { $rows[0].PSObject.Properties.Name -notcontains $_ })
if ($missingCols.Count -gt 0) {
    Write-PTCCLog -Message "Input file is missing required column(s): $($missingCols -join ', ')" -Level ERROR
    exit 2
}
$hasDestinationUrl = $rows[0].PSObject.Properties.Name -contains 'DestinationUrl'
if (-not $hasDestinationUrl) {
    Write-PTCCLog -Message 'Input file has no DestinationUrl column -- keeper selection will fall back to GroupId/first-seen only.' -Level WARN
}

# ---------------------------------------------------------------------------
# HELPERS
# ---------------------------------------------------------------------------
function ConvertTo-NormalizedUrl {
    param([string]$Url)
    if (-not $Url) { return '' }
    return $Url.Trim().TrimEnd('/').ToLowerInvariant()
}

function Test-IsRealUrl {
    param([string]$Url)
    return ($Url -and $Url.Trim().ToLower().StartsWith('http'))
}

function Test-PTCCIllegalSpoChar {
    # Checks only the site name (the part after /sites/ or /teams/, or the last path segment);
    # the scheme and host always contain ':' and '/' and are not part of the test.
    param([string]$Url)
    if (-not $Url) { return $false }
    $trimmed = $Url.Trim().TrimEnd('/')
    $match = [regex]::Match($trimmed, '(?i)/(sites|teams)/(.+)$')
    $siteName = if ($match.Success) { $match.Groups[2].Value } else { $trimmed.Substring($trimmed.LastIndexOf('/') + 1) }
    $illegal = [char[]]'/\|&(){}~#%*<>?:;"'''
    foreach ($c in $illegal) { if ($siteName.Contains($c)) { return $true } }
    return $false
}

# ---------------------------------------------------------------------------
# UNION-FIND CLUSTERING: same SourceUrl OR same GroupId -> same cluster
# ---------------------------------------------------------------------------
$parent = @{}
function Get-Root {
    param([int]$Id)
    if (-not $parent.ContainsKey($Id)) { $parent[$Id] = $Id }
    while ($parent[$Id] -ne $Id) {
        $parent[$Id] = $parent[$parent[$Id]]
        $Id = $parent[$Id]
    }
    return $Id
}
function Join-PTCCSet {
    param([int]$A, [int]$B)
    $rootA = Get-Root -Id $A
    $rootB = Get-Root -Id $B
    if ($rootA -ne $rootB) { $parent[$rootA] = $rootB }
}

$byUrl = @{}
$byGroup = @{}
for ($i = 0; $i -lt $rows.Count; $i++) {
    $r = $rows[$i]
    $urlKey = ConvertTo-NormalizedUrl -Url ([string]$r.SourceUrl)
    if ($urlKey) {
        if (-not $byUrl.ContainsKey($urlKey)) { $byUrl[$urlKey] = New-Object System.Collections.Generic.List[int] }
        $byUrl[$urlKey].Add($i)
    }
    $gid = "$($r.GroupId)".Trim()
    if ($gid) {
        if (-not $byGroup.ContainsKey($gid)) { $byGroup[$gid] = New-Object System.Collections.Generic.List[int] }
        $byGroup[$gid].Add($i)
    }
}

foreach ($ids in $byUrl.Values) {
    if ($ids.Count -gt 1) { for ($j = 1; $j -lt $ids.Count; $j++) { Join-PTCCSet -A $ids[0] -B $ids[$j] } }
}
foreach ($ids in $byGroup.Values) {
    if ($ids.Count -gt 1) { for ($j = 1; $j -lt $ids.Count; $j++) { Join-PTCCSet -A $ids[0] -B $ids[$j] } }
}

$clusters = @{}
for ($i = 0; $i -lt $rows.Count; $i++) {
    if ($parent.ContainsKey($i)) {
        $root = Get-Root -Id $i
        if (-not $clusters.ContainsKey($root)) { $clusters[$root] = New-Object System.Collections.Generic.List[int] }
        $clusters[$root].Add($i)
    }
}
$dupeClusters = @{}
foreach ($kv in $clusters.GetEnumerator()) {
    if ($kv.Value.Count -gt 1) { $dupeClusters[$kv.Key] = $kv.Value }
}

Write-PTCCLog -Message "Duplicate clusters found: $($dupeClusters.Count)" -Level INFO
$totalDupeRows = ($dupeClusters.Values | ForEach-Object -Process { $_.Count } | Measure-Object -Sum).Sum
if (-not $totalDupeRows) { $totalDupeRows = 0 }
Write-PTCCLog -Message "Total rows involved in a true duplicate cluster: $totalDupeRows" -Level INFO
# ---------------------------------------------------------------------------
# KEEPER SELECTION
# ---------------------------------------------------------------------------
function Get-KeeperRank {
    param([int]$Index)
    $r = $rows[$Index]
    $gid = "$($r.GroupId)".Trim()
    if ($hasDestinationUrl) {
        $v = [string](Get-PTCCRowValue -Row $r -Column 'DestinationUrl')
        if (Test-IsRealUrl -Url $v) {
            $tier = if (-not (Test-PTCCIllegalSpoChar -Url $v)) { 0 } else { 1 }
        }
        elseif ($v.Trim()) {
            $tier = 2
        }
        else {
            $tier = 3
        }
    }
    else {
        $tier = 3
    }
    return @($tier, $(if ($gid) { 0 } else { 1 }))
}

$dropIdx = New-Object System.Collections.Generic.HashSet[int]
$auditRows = New-Object System.Collections.Generic.List[object]
$clusterCounter = 0

foreach ($kv in $dupeClusters.GetEnumerator()) {
    $clusterCounter++
    $members = @($kv.Value)
    $ranked = $members | Sort-Object -Property @{Expression = { (Get-KeeperRank -Index $_)[0] }}, @{Expression = { (Get-KeeperRank -Index $_)[1] }}
    $keeper = $ranked[0]

    foreach ($m in $members) {
        $isKeep = ($m -eq $keeper)
        if (-not $isKeep) { [void]$dropIdx.Add($m) }
        $r = $rows[$m]
        $auditRows.Add([PSCustomObject]@{
            ClusterId   = $clusterCounter
            Status      = if ($isKeep) { 'KEPT' } else { 'DROPPED (duplicate)' }
            Title       = Get-PTCCRowValue -Row $r -Column 'Title'
            SourceUrl   = $r.SourceUrl
            DestinationUrl = if ($hasDestinationUrl) { $r.DestinationUrl } else { '' }
            ServerLabel = Get-PTCCRowValue -Row $r -Column 'ServerLabel'
            FolderName  = Get-PTCCRowValue -Row $r -Column 'FolderName'
            Batch       = Get-PTCCRowValue -Row $r -Column 'Batch'
            GroupId     = $r.GroupId
        })
    }
}

Write-PTCCLog -Message "Rows to drop: $($dropIdx.Count)" -Level INFO
Write-PTCCLog -Message "Final row count after dedup: $($rows.Count - $dropIdx.Count)" -Level SUCCESS
# ---------------------------------------------------------------------------
# OPTIONAL: coincidental same-Title-different-site groups (informational)
# ---------------------------------------------------------------------------
$coincidental = @()
if ($ReportCoincidentalTitles) {
    $droppedIds = New-Object System.Collections.Generic.HashSet[int]
    foreach ($i in $dropIdx) { [void]$droppedIds.Add($i) }

    $byTitle = @{}
    for ($i = 0; $i -lt $rows.Count; $i++) {
        if ($droppedIds.Contains($i)) { continue }
        $t = ([string](Get-PTCCRowValue -Row $rows[$i] -Column 'Title')).Trim()
        if (-not $t) { continue }
        if (-not $byTitle.ContainsKey($t)) { $byTitle[$t] = New-Object System.Collections.Generic.List[int] }
        $byTitle[$t].Add($i)
    }
    foreach ($kv in $byTitle.GetEnumerator()) {
        if ($kv.Value.Count -gt 1) { $coincidental += , @($kv.Value) }
    }
    Write-PTCCLog -Message "Coincidental same-Title-different-site groups: $($coincidental.Count)" -Level INFO
}

# ---------------------------------------------------------------------------
# EXPORT
# ---------------------------------------------------------------------------
$outRows = New-Object System.Collections.Generic.List[object]
for ($i = 0; $i -lt $rows.Count; $i++) {
    if (-not $dropIdx.Contains($i)) { $outRows.Add($rows[$i]) }
}

$coinRows = New-Object -TypeName System.Collections.Generic.List[object]
if ($ReportCoincidentalTitles -and $coincidental.Count -gt 0) {
    $gid = 0
    foreach ($grp in $coincidental) {
        $gid++
        foreach ($i in $grp) {
            $r = $rows[$i]
            $coinRows.Add([PSCustomObject]@{
                GroupId_Note = 'Different site, same Title only'
                ClusterId    = $gid
                Title        = Get-PTCCRowValue -Row $r -Column 'Title'
                SourceUrl    = $r.SourceUrl
                ServerLabel  = Get-PTCCRowValue -Row $r -Column 'ServerLabel'
                FolderName   = Get-PTCCRowValue -Row $r -Column 'FolderName'
                Batch        = Get-PTCCRowValue -Row $r -Column 'Batch'
                GroupId      = $r.GroupId
            })
        }
    }
}

try {
    if ($outputAsCsv) {
        $outDir = Split-Path -Path $OutputFile -Parent
        $outBase = [System.IO.Path]::GetFileNameWithoutExtension($OutputFile)
        $csvParams = @{ Encoding = 'UTF8' }
        if ($PSVersionTable.PSEdition -eq 'Desktop') { $csvParams['NoTypeInformation'] = $true }
        $outRows | Export-Csv -LiteralPath $OutputFile @csvParams
        if ($auditRows.Count -gt 0) { $auditRows | Export-Csv -LiteralPath (Join-Path -Path $outDir -ChildPath "${outBase}_DedupAudit.csv") @csvParams }
        if ($coinRows.Count -gt 0) { $coinRows | Export-Csv -LiteralPath (Join-Path -Path $outDir -ChildPath "${outBase}_SameTitleDifferentSite.csv") @csvParams }
    }
    else {
        Remove-Item -LiteralPath $OutputFile -Force -ErrorAction SilentlyContinue
        $outRows | Export-Excel -Path $OutputFile -WorksheetName 'Sites' -AutoSize -FreezeTopRow -BoldTopRow -TableStyle Medium2
        if ($auditRows.Count -gt 0) {
            $auditRows | Export-Excel -Path $OutputFile -WorksheetName 'DedupAudit' -AutoSize -FreezeTopRow -BoldTopRow -TableStyle Medium6
        }
        if ($coinRows.Count -gt 0) {
            $coinRows | Export-Excel -Path $OutputFile -WorksheetName 'SameTitleDifferentSite' -AutoSize -FreezeTopRow -BoldTopRow -TableStyle Medium4
        }
    }
    Write-PTCCLog -Message "Output written: $OutputFile" -Level SUCCESS
}
catch {
    Write-PTCCLog -Message "Failed to write output file: $($_.Exception.Message)" -Level ERROR
    exit 1
}

Write-PTCCLog -Message '=== DEDUP SUMMARY ===' -Level INFO
Write-PTCCLog -Message ("Input rows            : {0}" -f $rows.Count) -Level INFO
Write-PTCCLog -Message ("Duplicate clusters     : {0}" -f $dupeClusters.Count) -Level INFO
Write-PTCCLog -Message ("Rows dropped            : {0}" -f $dropIdx.Count) -Level INFO
Write-PTCCLog -Message ("Final row count         : {0}" -f $outRows.Count) -Level SUCCESS
Write-PTCCLog -Message "$ScriptName v$ScriptVersion complete."

# End of Script