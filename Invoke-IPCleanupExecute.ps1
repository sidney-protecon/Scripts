#Requires -Version 5.1

<#
.SYNOPSIS
    Securely overwrites and deletes only the files marked Approved = Y in a
    candidates CSV produced by Invoke-IPCleanupScan.ps1.
.DESCRIPTION
    Phase 2 of a three-phase cleanup workflow (Scan -> Execute -> Report).

    Reads the candidates CSV from Phase 1. For every row where the Approved
    column is exactly 'Y' (case-insensitive), this script:
      1. Records a SHA256 hash and file metadata for the manifest.
      2. Overwrites the file's bytes with cryptographically random data.
      3. Permanently deletes the file with Remove-Item.

    Rows with Approved not equal to 'Y' are skipped and logged as skipped.

    Correctness note: Remove-Item deletes permanently and does NOT send files
    to the Recycle Bin (that only happens via Explorer's own delete action).
    There is nothing to "empty from the Recycle Bin" for files removed this
    way. If you separately deleted matching files via File Explorer (not via
    this script), use the optional -PurgeRecycleBinByName switch, which uses
    the Shell.Application COM object to remove only Recycle Bin items whose
    original filename matches one of the approved rows. This requires no
    administrator rights, but Windows offers no way to securely overwrite an
    item already sitting in the Recycle Bin -- it can only be removed, not
    shredded, at that stage.

    This script requires no administrator rights. On an SSD, random-data
    overwrite destroys the file's readable content at the filesystem level,
    but cannot guarantee that wear-leveling has not left prior copies of the
    data on physical flash cells the OS no longer maps to this file. It is
    the strongest overwrite achievable without elevated access.
.PARAMETER CandidatesCsv
    Path to the CSV produced by Invoke-IPCleanupScan.ps1, after you have
    reviewed it and set Approved = Y on the rows to delete.
.PARAMETER OutputPath
    Folder where the action log CSV (input to Phase 3 reporting) is written.
    Defaults to the same folder as the candidates CSV.
.PARAMETER PurgeRecycleBinByName
    Optional. Also removes Recycle Bin items whose original filename matches
    an approved row. See correctness note above -- this removes, it does not
    shred, Recycle Bin contents.
.EXAMPLE
    .\Invoke-IPCleanupExecute.ps1 -CandidatesCsv '.\IPCleanup-Candidates-20260807-120000.csv' -WhatIf
    Shows exactly which approved files would be overwritten and deleted,
    without touching anything.
.EXAMPLE
    .\Invoke-IPCleanupExecute.ps1 -CandidatesCsv '.\IPCleanup-Candidates-20260807-120000.csv'
    Overwrites and deletes the approved files, prompting per file unless
    -Confirm:$false is also supplied.
.EXAMPLE
    .\Invoke-IPCleanupExecute.ps1 -Version
    Prints the script version and exits without doing any work.
.NOTES
    Version : 1.0.1
    Author  : Sidney
    Updated : 2026-08-07
    Changes : 1.0.1 - Renamed internal helper Overwrite-FileRandomBytes to
              Set-FileRandomContent to satisfy PSScriptAnalyzer
              PSUseApprovedVerbs ('Overwrite' is not an approved verb; 'Set'
              is). No behavioral change.
              1.0.0 - Initial version.

    Idempotent: re-running against the same CSV after a successful run finds
    the approved files already gone and logs them as "already removed",
    not as an error.
#>

[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory, Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string]$CandidatesCsv,

    [string]$OutputPath,

    [switch]$PurgeRecycleBinByName,

    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$ScriptVersion = '1.0.1'

function Write-VersionBanner {
    Write-Output "Invoke-IPCleanupExecute.ps1 - Version $ScriptVersion"
}

if ($Version) {
    Write-VersionBanner
    return
}

Write-VersionBanner

if (-not (Test-Path -LiteralPath $CandidatesCsv)) {
    throw "Candidates CSV not found: $CandidatesCsv"
}

if (-not $OutputPath) {
    $OutputPath = Split-Path -Parent (Resolve-Path -LiteralPath $CandidatesCsv)
}
if (-not (Test-Path -LiteralPath $OutputPath)) {
    New-Item -Path $OutputPath -ItemType Directory -Force | Out-Null
}

$timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$actionLogCsvPath = Join-Path $OutputPath "IPCleanup-ActionLog-$timestamp.csv"
$runLogPath = Join-Path $OutputPath "IPCleanup-RunLog-$timestamp.txt"

function Write-RunLog {
    param([string]$Message, [string]$Level = 'INFO')
    $line = "[{0}] [{1}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Add-Content -Path $runLogPath -Value $line -Encoding UTF8
    switch ($Level) {
        'WARN'    { Write-Warning $Message }
        'ERROR'   { Write-Warning $Message }
        'SUCCESS' { Write-Output $Message }
        default   { Write-Verbose $Message }
    }
}

function Get-FileHashSafe {
    param([string]$Path)
    try {
        return (Get-FileHash -LiteralPath $Path -Algorithm SHA256 -ErrorAction Stop).Hash
    }
    catch {
        return 'UNAVAILABLE'
    }
}

function Set-FileRandomContent {
    [CmdletBinding()]
    param([string]$Path)

    $fileInfo = Get-Item -LiteralPath $Path
    $length = $fileInfo.Length

    if ($length -eq 0) {
        return
    }

    $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    $bufferSize = 1MB
    $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)

    try {
        $remaining = $length
        $buffer = New-Object byte[] $bufferSize
        while ($remaining -gt 0) {
            $chunk = [Math]::Min($bufferSize, $remaining)
            $rng.GetBytes($buffer)
            $stream.Write($buffer, 0, [int]$chunk)
            $remaining -= $chunk
        }
        $stream.Flush()
    }
    finally {
        $stream.Close()
        $rng.Dispose()
    }
}

function Remove-RecycleBinItemsByName {
    [CmdletBinding()]
    param([string[]]$FileNames)

    try {
        $shell = New-Object -ComObject 'Shell.Application'
        $recycleBin = $shell.Namespace(10)
    }
    catch {
        Write-RunLog "Could not access Recycle Bin via Shell.Application: $($_.Exception.Message)" -Level 'WARN'
        return
    }

    if ($null -eq $recycleBin) {
        Write-RunLog 'Recycle Bin namespace unavailable.' -Level 'WARN'
        return
    }

    foreach ($item in @($recycleBin.Items())) {
        $itemName = $item.Name
        if ($FileNames -contains $itemName) {
            try {
                Write-RunLog "Removing Recycle Bin item: $itemName"
                $item.InvokeVerb('delete')
            }
            catch {
                Write-RunLog "Failed to remove Recycle Bin item '$itemName': $($_.Exception.Message)" -Level 'WARN'
            }
        }
    }
}

# ---------------------------------------------------------------------------
# Load and validate candidates
# ---------------------------------------------------------------------------

Write-RunLog "Loading candidates CSV: $CandidatesCsv"
$candidates = Import-Csv -Path $CandidatesCsv

$approved = @($candidates | Where-Object { $_.Approved -and $_.Approved.Trim().ToUpperInvariant() -eq 'Y' })
$skipped = @($candidates | Where-Object { -not ($_.Approved -and $_.Approved.Trim().ToUpperInvariant() -eq 'Y') })

Write-Output "Total candidate rows : $($candidates.Count)"
Write-Output "Approved for deletion: $($approved.Count)"
Write-Output "Skipped (not Y)      : $($skipped.Count)"
Write-Output ''

if ($approved.Count -eq 0) {
    Write-RunLog 'No rows marked Approved = Y. Nothing to do.' -Level 'WARN'
    Write-VersionBanner
    return
}

$actionResults = [System.Collections.Generic.List[object]]::new()
$total = $approved.Count
$i = 0
$succeeded = 0
$failed = 0
$alreadyGone = 0

foreach ($row in $approved) {
    $i++
    if ($total -gt 20) {
        Write-Progress -Activity 'Overwriting and deleting approved files' -Status $row.FileName -PercentComplete (($i / $total) * 100)
    }

    $path = $row.FullName
    $action = [PSCustomObject]@{
        FullName      = $path
        FileName      = $row.FileName
        Keyword       = $row.Keyword
        Confidence    = $row.Confidence
        SizeBytes     = $row.SizeBytes
        Sha256Before  = ''
        Status        = ''
        Detail        = ''
        Timestamp     = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
    }

    if (-not (Test-Path -LiteralPath $path)) {
        $action.Status = 'AlreadyRemoved'
        $action.Detail = 'File not present at execution time (already removed or moved).'
        $alreadyGone++
        Write-RunLog "Already removed, skipping: $path"
        $actionResults.Add($action)
        continue
    }

    try {
        $action.Sha256Before = Get-FileHashSafe -Path $path

        if ($PSCmdlet.ShouldProcess($path, 'Overwrite with random data and permanently delete')) {
            Set-FileRandomContent -Path $path
            Remove-Item -LiteralPath $path -Force
            $action.Status = 'Deleted'
            $action.Detail = 'Overwritten with random data, then permanently deleted (not sent to Recycle Bin).'
            $succeeded++
            Write-RunLog "Deleted: $path" -Level 'SUCCESS'
        }
        else {
            $action.Status = 'WhatIf'
            $action.Detail = 'Would have overwritten and deleted (WhatIf mode, no changes made).'
        }
    }
    catch {
        $action.Status = 'Failed'
        $action.Detail = $_.Exception.Message
        $failed++
        Write-RunLog "Failed to process $path : $($_.Exception.Message)" -Level 'ERROR'
    }

    $actionResults.Add($action)
}

if ($total -gt 20) {
    Write-Progress -Activity 'Overwriting and deleting approved files' -Completed
}

foreach ($row in $skipped) {
    $actionResults.Add([PSCustomObject]@{
        FullName     = $row.FullName
        FileName     = $row.FileName
        Keyword      = $row.Keyword
        Confidence   = $row.Confidence
        SizeBytes    = $row.SizeBytes
        Sha256Before = ''
        Status       = 'SkippedNotApproved'
        Detail       = 'Approved column was not Y at execution time.'
        Timestamp    = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
    })
}

if ($PurgeRecycleBinByName -and $succeeded -gt 0) {
    $namesToPurge = @($approved | Select-Object -ExpandProperty FileName)
    if ($PSCmdlet.ShouldProcess('Recycle Bin', 'Remove items matching approved filenames')) {
        Remove-RecycleBinItemsByName -FileNames $namesToPurge
    }
}

$actionResults | Export-Csv -Path $actionLogCsvPath -NoTypeInformation -Encoding UTF8

# ---------------------------------------------------------------------------
# Summary banner
# ---------------------------------------------------------------------------

Write-Output ''
Write-Output '==================== EXECUTION SUMMARY ===================='
Write-Output "Approved rows        : $($approved.Count)"
Write-Output "  Deleted            : $succeeded"
Write-Output "  Already removed    : $alreadyGone"
Write-Output "  Failed             : $failed"
Write-Output "Skipped (not approved): $($skipped.Count)"
Write-Output "Action log CSV       : $actionLogCsvPath"
Write-Output "Run log              : $runLogPath"
Write-Output '============================================================='
Write-Output ''
Write-Output 'NEXT STEP: Run Export-IPCleanupManifest.ps1 -ActionLogCsv "<path above>"'
Write-Output 'to generate the Excel manifest, HTML manifest, and Word executive summary.'
Write-Output ''

Write-VersionBanner

# End of Script