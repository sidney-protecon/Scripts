#Requires -Version 5.1
<#
.SYNOPSIS
    Merges per-server copies of a Keraunos FullMatchMap CSV (Server<N>_Keraunos_T2T_FullMatchMap_*.csv)
    into one current MAIN file.

.DESCRIPTION
    Each migration server keeps its own local copy of the same master FullMatchMap CSV. The
    static/plan columns (SourceUrl, DestinationUrl, ObjectType, etc.) are identical across every
    server's copy -- only the live-run columns (MigrationStatus, LastRunUtc, LastAction,
    LastSuccesses, LastWarnings, LastErrors, LastError) get populated locally, and only on the one
    server that actually processed that row's site.

    For each SourceUrl this script:
      1. Collects every input file's row for that URL.
      2. Finds every file that reports a non-blank LastRunUtc for it.
      3. If none do, keeps the (identical) static baseline row as-is.
      4. If exactly one does, that file's full row wins (it is the only server that has actually
         run this site).
      5. If more than one does (a genuine conflict -- e.g. a stale/partial re-export superseded by
         a later full run), the row with the LATEST LastRunUtc timestamp wins, and the conflict is
         written to the change log for review.

    Files that do not match the expected 47-column schema (for example, a corrupted export where a
    shifted delimiter exploded one row across thousands of extra columns) are auto-recovered by
    keeping only the first 39 known columns and the last 7 known columns and discarding everything
    in between; the recovered DeltaBatch value cannot be reconstructed and is left blank for those
    rows, which is called out in a warning.

.PARAMETER InputPath
    Folder containing the per-server Server<N>_Keraunos_T2T_FullMatchMap_<id>_MAIN.csv (or
    similarly named) files to merge. Default: current directory.

.PARAMETER OutputCsv
    Path for the merged MAIN CSV. Default: the first input file's name without its "Server<N>_"
    prefix (for example Keraunos_T2T_FullMatchMap_<id>_MAIN.csv), in the current directory.

.PARAMETER ChangeLogCsv
    Path for the change-log CSV listing every row that was updated by a live run, and any
    conflicts. Default: .\Keraunos_T2T_FullMatchMap_MergeChangeLog.csv

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    .\Merge-KeraunosFullMatchMap.ps1 -InputPath 'C:\Migration\Keraunos\Exports'

.EXAMPLE
    .\Merge-KeraunosFullMatchMap.ps1 -InputPath '.\Exports' -OutputCsv '.\Keraunos_T2T_FullMatchMap_MAIN.csv'

.NOTES
    Version     : 1.1.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 or PowerShell 7 (no ShareGate cmdlets used)

    Read-only on the inputs; writes the merged CSV and the change log (UTF-8 without BOM, CRLF,
    all fields quoted). Existing output files are replaced.

    Changelog
    1.1.0 (2026-12-09) Made client-neutral: the default output name is taken from the input files
                       instead of a fixed engagement-specific file name, and the project line is
                       removed from the help. Output paths are resolved against the PowerShell
                       location before .NET writes them (a relative path could land in the
                       process's start folder). The merged output and the change log are no longer
                       read back as inputs when they sit in -InputPath (both match the input filter,
                       so a rerun in the same folder merged its own earlier output). Strict mode,
                       -Version/-v, Write-Information instead
                       of Write-Host, exit code 1 when no input file is found, labelled attribution
                       block. Merge rules unchanged.
    1.0.0              Initial version.
#>

[CmdletBinding()]
param(
    [string]$InputPath = '.',

    [string]$OutputCsv = '',

    [string]$ChangeLogCsv = '.\Keraunos_T2T_FullMatchMap_MergeChangeLog.csv',

    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$ScriptName = 'Merge-KeraunosFullMatchMap'
$ScriptVersion = '1.1.0'
if ($Version) {
    Write-Output "$ScriptName $ScriptVersion"
    return
}
Write-Information -MessageData "== $ScriptName $ScriptVersion =="
Write-Information -MessageData "Started  : $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz'))"

# The canonical 47-column schema. Position 39 (0-based) is DeltaBatch -- the
# column most likely to be lost if a file gets corrupted/exploded, since it
# sits right at the boundary between the "plan" columns and the "run status"
# columns.
$CanonicalHeader = @(
    'MatchState','ObjectType','CreatedBy','SourceUrl','SourceGroupId','SourceTitle',
    'SourceMB','DestinationUrl','DestGroupId','DestExists','DestMB','DestTemplate',
    'GroupIdSource','Reason','Codeword','MigrateFlag','ExclusionReason',
    'ParentSourceGroupId','ParentDestGroupId','ParentSourceUrl','ParentTitle',
    'ShapeMismatch','ReviewNeeded','Server','SessionCount','FirstSessionDate',
    'SessionDestUrl','ServerV12','ServerNo','ServerLabel','VMName','SessionId',
    'SessionStatus','SessionStartDate','SessionMatchTier','DeltaState',
    'ServerCorrected','ExcludedSPO','ExclusionReasonDelta','DeltaBatch',
    'MigrationStatus','LastRunUtc','LastAction','LastSuccesses','LastWarnings',
    'LastErrors','LastError'
)

function Get-PTCCRecoveredRow {
    param([string]$Path)

    $rows = @(Import-Csv -LiteralPath $Path)
    if ($rows.Count -eq 0) { return @() }

    $actualHeader = @($rows[0].PSObject.Properties.Name)
    if ($actualHeader.Count -eq $CanonicalHeader.Count -and
        -not (Compare-Object -ReferenceObject $actualHeader -DifferenceObject $CanonicalHeader -SyncWindow 0)) {
        Write-Verbose "$Path : schema OK ($($rows.Count) rows)"
        return $rows
    }

    Write-Warning "$Path : header does not match the canonical 47-column schema (found $($actualHeader.Count) columns). Attempting recovery by keeping the first 39 and last 7 known columns."

    $rawRows = Import-Csv -LiteralPath $Path -Header $actualHeader | Select-Object -Skip 1
    # (Import-Csv above re-reads with an explicit -Header to get raw ordered
    #  values back out via property enumeration order, since PSCustomObject
    #  property order matches column order on read.)

    $recovered = @(foreach ($r in $rawRows) {
        $vals = @()
        $props = @($r.PSObject.Properties.Value)
        $vals += $props[0..38]          # first 39 known columns
        $vals += ''                     # DeltaBatch: unrecoverable, left blank
        $vals += $props[-7..-1]         # last 7 known columns
        $obj = [ordered]@{}
        for ($i = 0; $i -lt $CanonicalHeader.Count; $i++) {
            $obj[$CanonicalHeader[$i]] = $vals[$i]
        }
        [PSCustomObject]$obj
    })

    Write-Warning "$Path : recovered $($recovered.Count) row(s); DeltaBatch could not be reconstructed for this file and was left blank."
    return $recovered
}

function ConvertTo-NullableDateTime {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
    $dt = [datetime]::MinValue
    if ([datetime]::TryParseExact(
            $Value.Trim(), 'yyyy-MM-dd HH:mm:ss',
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::None, [ref]$dt)) {
        return $dt
    }
    if ([datetime]::TryParse($Value.Trim(), [ref]$dt)) { return $dt }
    return $null
}

# ---------------------------------------------------------------------------
# Load every input file
# ---------------------------------------------------------------------------
$inputFiles = @(Get-ChildItem -LiteralPath $InputPath -Filter '*Keraunos_T2T_FullMatchMap*.csv' -File |
    Where-Object -FilterScript { $_.Name -notlike '*MergeChangeLog*' })
if ($inputFiles.Count -eq 0) {
    Write-Error -Message "No Keraunos_T2T_FullMatchMap*.csv files found under $InputPath" -ErrorAction Continue
    exit 1
}
if (-not $OutputCsv) {
    # Same name as the per-server copies without their "Server<N>_" prefix.
    $OutputCsv = Join-Path -Path '.' -ChildPath ($inputFiles[0].Name -replace '^[^_]+_(?=Keraunos_)', '')
}
# .NET writes relative paths against the process start folder, so resolve them here first.
$OutputCsv = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputCsv)
$ChangeLogCsv = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ChangeLogCsv)
$inputFiles = @($inputFiles | Where-Object -FilterScript { $_.FullName -ne $OutputCsv })
if ($inputFiles.Count -eq 0) {
    Write-Error -Message "The only matching file under $InputPath is the output file itself: $OutputCsv" -ErrorAction Continue
    exit 1
}

$perFileRows = @{}
foreach ($f in $inputFiles) {
    $label = ($f.BaseName -split '_')[0]   # e.g. 'Server3' from 'Server3_Keraunos_...'
    $rows = @(Get-PTCCRecoveredRow -Path $f.FullName)
    $byUrl = @{}
    foreach ($row in $rows) { $byUrl[$row.SourceUrl] = $row }
    $perFileRows[$label] = $byUrl
    Write-Information -MessageData "Loaded $label from $($f.Name): $($rows.Count) row(s)"
}

$labels = @($perFileRows.Keys)
$allUrls = @()
foreach ($lbl in $labels) {
    $allUrls = @($allUrls + @($perFileRows[$lbl].Keys) | Select-Object -Unique)
}

# ---------------------------------------------------------------------------
# Merge
# ---------------------------------------------------------------------------
$merged     = New-Object System.Collections.Generic.List[object]
$changeLog  = New-Object System.Collections.Generic.List[object]

foreach ($url in $allUrls) {
    $candidates = @()
    foreach ($lbl in $labels) {
        $row = $perFileRows[$lbl][$url]
        if (-not $row) { continue }
        $ts = ConvertTo-NullableDateTime -Value $row.LastRunUtc
        if ($ts) { $candidates += [PSCustomObject]@{ Label = $lbl; Row = $row; Ts = $ts } }
    }

    if ($candidates.Count -eq 0) {
        $baseline = $null
        foreach ($lbl in $labels) { if ($perFileRows[$lbl][$url]) { $baseline = $perFileRows[$lbl][$url]; break } }
        $merged.Add($baseline) | Out-Null
        continue
    }

    $sorted = @($candidates | Sort-Object -Property Ts)
    $winner = $sorted[-1]
    $merged.Add($winner.Row) | Out-Null

    $otherLabels = ($sorted | Select-Object -First ($sorted.Count - 1) | ForEach-Object { $_.Label }) -join ';'
    $changeLog.Add([PSCustomObject]@{
        SourceUrl                 = $url
        WinningServer              = $winner.Label
        LastRunUtc                 = $winner.Row.LastRunUtc
        MigrationStatus            = $winner.Row.MigrationStatus
        LastAction                 = $winner.Row.LastAction
        ConflictWithOlderRunsFrom  = $otherLabels
        Note                       = if ($sorted.Count -gt 1) { 'Multiple servers reported a run for this site; latest LastRunUtc kept, older run(s) noted above.' } else { '' }
    }) | Out-Null
}

# ---------------------------------------------------------------------------
# Write output (UTF-8, no BOM, CRLF line endings, all fields quoted)
# ---------------------------------------------------------------------------
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

$mergedCsv = ($merged | ConvertTo-Csv -NoTypeInformation) -join "`r`n"
[System.IO.File]::WriteAllText($OutputCsv, $mergedCsv + "`r`n", $utf8NoBom)

$logCsv = ($changeLog | ConvertTo-Csv -NoTypeInformation) -join "`r`n"
[System.IO.File]::WriteAllText($ChangeLogCsv, $logCsv + "`r`n", $utf8NoBom)

Write-Information -MessageData ''
Write-Information -MessageData "Merged rows        : $($merged.Count)"
Write-Information -MessageData "Rows updated by a live run : $($changeLog.Count)"
Write-Information -MessageData "Conflicts (multiple servers ran the same site) : $((@($changeLog | Where-Object -FilterScript { $_.ConflictWithOlderRunsFrom })).Count)"
Write-Information -MessageData "Output   : $OutputCsv"
Write-Information -MessageData "ChangeLog: $ChangeLogCsv"
Write-Information -MessageData "Ended    : $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz'))"

# End of Script
