#Requires -Version 5.1

<#
.SYNOPSIS
    Scans a local folder and counts the ShareGate migration report files in it: ZIP archives
    (including ZIPs nested inside ZIPs), CSV summaries and item-level log files.

.DESCRIPTION
    Read-only. Walks -Path recursively, opens every ZIP archive (without extracting it) and counts
    its entries by kind: nested ZIPs, summary CSVs (0_Summary*.csv), item-level log CSVs and other
    files. With -ExtractNested, ZIPs inside ZIPs are extracted one at a time to a temporary folder,
    counted and deleted again. Prints a totals report, an optional per-ZIP table and a
    per-subfolder summary.

.PARAMETER Path
    Root folder to scan (searched recursively), for example the folder the ShareGate reports were
    collected into.

.PARAMETER ExtractNested
    Also extracts and counts the files inside nested ZIPs (ZIPs inside ZIPs). Default: off (only
    the outer ZIPs and the entries listed in their index are counted).

.PARAMETER ShowDetail
    Shows the per-ZIP table in addition to the totals.

.PARAMETER PassThru
    Also returns one object per outer ZIP (ZipName, Folder, SizeMB, InnerZips, InnerCSVs,
    SummaryCSVs, ItemLogCSVs, OtherFiles, TotalEntries, Error) for export or filtering.

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    .\Get-PTCCMigrationLogInventory.ps1 -Path 'D:\MigrationReports'

.EXAMPLE
    .\Get-PTCCMigrationLogInventory.ps1 -Path 'D:\MigrationReports' -ShowDetail

.EXAMPLE
    .\Get-PTCCMigrationLogInventory.ps1 -Path 'D:\MigrationReports' -ExtractNested -PassThru | Export-Csv -LiteralPath '.\ZipInventory.csv' -Encoding UTF8

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 or PowerShell 7

    Read-only: nothing under -Path is changed. With -ExtractNested, nested ZIPs are extracted to
    a temporary folder that is removed at the end.

    Changelog
    2.0.0 (2026-12-09) Renamed from Get-MigrationLogInventory.ps1 (ProteconCorp, LLC naming) and made
                       client-neutral: -Path is now required (the default was a client server
                       account's folder). Write-Information instead of Write-Host, strict mode with
                       errors stopping the script, -Version/-v, new -PassThru, temporary folder from
                       the system temp path, subfolder names worked out from the resolved root (a
                       relative or trailing-slash -Path gave wrong folder names), labelled
                       attribution block. Counting rules unchanged.
    1.0.0              Initial release.
#>
[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateNotNullOrEmpty()]
    [string]$Path,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$ExtractNested,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$ShowDetail,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$PassThru,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (-not $PSBoundParameters.ContainsKey('InformationAction')) { $InformationPreference = 'Continue' }

$ScriptName = 'Get-PTCCMigrationLogInventory'
$ScriptVersion = '2.0.0'
if ($Version) {
    Write-Output "$ScriptName $ScriptVersion"
    return
}

function Write-PTCCOk { param([string]$Message) Write-Information -MessageData "  OK $Message" }
function Write-PTCCStep { param([string]$Message) Write-Information -MessageData "  -> $Message" }
function Write-PTCCSeparator { Write-Information -MessageData ('  ' + '-' * 70) }

Add-Type -AssemblyName System.IO.Compression.FileSystem

Write-Information -MessageData ''
Write-Information -MessageData "  ============================================================"
Write-Information -MessageData "  Migration Log Inventory ($ScriptName v$ScriptVersion)"
Write-Information -MessageData "  ============================================================"
Write-Information -MessageData ''
Write-Information -MessageData "  Scanning: $Path"
Write-Information -MessageData ''

if (-not (Test-Path -LiteralPath $Path -PathType Container)) {
    Write-Error -Message "Path not found or not a folder: $Path" -ErrorAction Continue
    exit 1
}
$Path = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path).TrimEnd('\', '/')
$rootPrefixLength = $Path.Length

# Collect all files recursively
Write-PTCCStep "Scanning folder tree..."
$allFiles = @(Get-ChildItem -LiteralPath $Path -Recurse -File -ErrorAction SilentlyContinue)
Write-PTCCOk "Found $($allFiles.Count) total file(s) on disk."
Write-Information -MessageData ''

# Categorise by extension
$outerZips  = @($allFiles | Where-Object { $_.Extension -eq '.zip' })
$csvFiles   = @($allFiles | Where-Object { $_.Extension -eq '.csv' })
$xlsxFiles  = @($allFiles | Where-Object { $_.Extension -eq '.xlsx' })

$totalSizeBytes = [double]0
if ($allFiles.Count -gt 0) { $totalSizeBytes = [double](($allFiles | Measure-Object -Property Length -Sum).Sum) }
$totalSizeMB    = [math]::Round($totalSizeBytes / 1MB, 1)
$totalSizeGB    = [math]::Round($totalSizeBytes / 1GB, 2)

# Inspect contents of each ZIP
Write-PTCCStep "Inspecting ZIP contents..."
$zipDetail = [System.Collections.Generic.List[PSObject]]::new()

$innerZipCount       = 0
$innerCsvCount       = 0
$innerSummaryCount   = 0
$innerItemLogCount   = 0
$innerOtherCount     = 0
$zipsWithErrors      = 0

foreach ($zip in $outerZips) {
    $detail = [PSCustomObject]@{
        ZipName       = $zip.Name
        Folder        = $(if ($zip.DirectoryName.Length -gt $rootPrefixLength) { $zip.DirectoryName.Substring($rootPrefixLength).TrimStart('\', '/') } else { '' })
        SizeMB        = [math]::Round($zip.Length / 1MB, 2)
        InnerZips     = 0
        InnerCSVs     = 0
        SummaryCSVs   = 0
        ItemLogCSVs   = 0
        OtherFiles    = 0
        TotalEntries  = 0
        Error         = ''
    }

    try {
        $zf = [System.IO.Compression.ZipFile]::OpenRead($zip.FullName)
        try {
            $entries = @($zf.Entries)
            $detail.TotalEntries = $entries.Count

            foreach ($entry in $entries) {
                $name = $entry.Name
                $ext  = [System.IO.Path]::GetExtension($name).ToLower()

                if ($ext -eq '.zip') {
                    $detail.InnerZips++
                    $innerZipCount++
                } elseif ($ext -eq '.csv') {
                    $detail.InnerCSVs++
                    $innerCsvCount++
                    if ($name -like '0_Summary*') {
                        $detail.SummaryCSVs++
                        $innerSummaryCount++
                    } else {
                        $detail.ItemLogCSVs++
                        $innerItemLogCount++
                    }
                } else {
                    $detail.OtherFiles++
                    $innerOtherCount++
                }
            }
        } finally {
            $zf.Dispose()
        }
    } catch {
        $detail.Error = $_.Exception.Message.Split([char]10)[0]
        $zipsWithErrors++
    }

    $zipDetail.Add($detail)
}

Write-PTCCOk "ZIP inspection complete."

# --- Nested ZIPs (ZIPs inside ZIPs) ---
$nestedCsvCount   = 0
$nestedItemCount  = 0
$nestedZipErrors  = 0

if ($ExtractNested -and $innerZipCount -gt 0) {
    Write-PTCCStep "Extracting and counting contents of nested ZIPs ($innerZipCount found)..."
    $tempDir = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath "MigLogScan_$(Get-Date -Format 'yyyyMMddHHmmss')"
    $null = New-Item -ItemType Directory -Path $tempDir -Force

    foreach ($zip in $outerZips) {
        try {
            $outerZf = [System.IO.Compression.ZipFile]::OpenRead($zip.FullName)
            try {
                $innerZipEntries = @($outerZf.Entries | Where-Object { [System.IO.Path]::GetExtension($_.Name) -eq '.zip' })
                foreach ($innerEntry in $innerZipEntries) {
                    $tempInner = Join-Path -Path $tempDir -ChildPath $innerEntry.Name
                    [System.IO.Compression.ZipFileExtensions]::ExtractToFile($innerEntry, $tempInner, $true)
                    try {
                        $innerZf = [System.IO.Compression.ZipFile]::OpenRead($tempInner)
                        try {
                            foreach ($e in $innerZf.Entries) {
                                $ext = [System.IO.Path]::GetExtension($e.Name).ToLower()
                                if ($ext -eq '.csv') {
                                    $nestedCsvCount++
                                    if ($e.Name -notlike '0_Summary*') { $nestedItemCount++ }
                                }
                            }
                        } finally { $innerZf.Dispose() }
                    } catch { $nestedZipErrors++ }
                    Remove-Item -LiteralPath $tempInner -Force -ErrorAction SilentlyContinue
                }
            } finally { $outerZf.Dispose() }
        } catch { $nestedZipErrors++ }
    }

    Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue
    Write-PTCCOk "Nested ZIP scan complete."
}

Write-Information -MessageData ''

# --- Per-folder breakdown ---
if ($ShowDetail) {
    Write-PTCCSeparator
    Write-Information -MessageData "  PER-ZIP DETAIL"
    Write-PTCCSeparator
    Write-Information -MessageData ("  {0,-45} {1,7}  {2,6}  {3,8}  {4,8}  {5,7}" -f  'ZIP FILE', 'SIZE MB', 'INNER', 'SUMMARY', 'ITEM LOG', 'ENTRIES')
    Write-Information -MessageData ("  " + "-"*95)

    foreach ($d in ($zipDetail | Sort-Object -Property Folder, ZipName)) {
        $prefix = if ($d.Folder) { "$($d.Folder)\" } else { '' }
        $name   = "$prefix$($d.ZipName)"
        if ($name.Length -gt 45) { $name = "..." + $name.Substring($name.Length - 42) }
        $errFlag = if ($d.Error) { ' !ERR' } else { '' }
        Write-Information -MessageData ("  {0,-45} {1,7}  {2,6}  {3,8}  {4,8}  {5,7}{6}" -f  $name, $d.SizeMB, $d.InnerZips, $d.SummaryCSVs, $d.ItemLogCSVs, $d.TotalEntries, $errFlag)
    }
    Write-Information -MessageData ''
}

# --- Grand total report ---
Write-PTCCSeparator
Write-Information -MessageData ''
Write-Information -MessageData "  INVENTORY TOTALS"
Write-Information -MessageData ''
Write-Information -MessageData ("  {0,-40} {1,8}" -f "Files on disk (total)",            $allFiles.Count)
Write-Information -MessageData ("  {0,-40} {1,8}" -f "Total size on disk",               "${totalSizeMB} MB ($totalSizeGB GB)")
Write-Information -MessageData ''
Write-Information -MessageData ("  {0,-40} {1,8}" -f "Outer ZIP archives",               $outerZips.Count)
Write-Information -MessageData ("  {0,-40} {1,8}" -f "  with errors reading",            $zipsWithErrors)
Write-Information -MessageData ("  {0,-40} {1,8}" -f "CSV files on disk (not in ZIPs)",  $csvFiles.Count)
Write-Information -MessageData ("  {0,-40} {1,8}" -f "Excel files on disk",              $xlsxFiles.Count)
Write-Information -MessageData ''
Write-Information -MessageData ("  Inside all ZIPs:" )
Write-Information -MessageData ("  {0,-40} {1,8}" -f "  Total entries across all ZIPs",  $(if ($zipDetail.Count -gt 0) { ($zipDetail | Measure-Object -Property TotalEntries -Sum).Sum } else { 0 }))
Write-Information -MessageData ("  {0,-40} {1,8}" -f "  Nested ZIPs (inside outer ZIPs)",$innerZipCount)
Write-Information -MessageData ("  {0,-40} {1,8}" -f "  Summary CSVs (0_Summary*.csv)",  $innerSummaryCount)
Write-Information -MessageData ("  {0,-40} {1,8}" -f "  Item-level log CSVs",            $innerItemLogCount)
Write-Information -MessageData ("  {0,-40} {1,8}" -f "  Other files",                    $innerOtherCount)

if ($ExtractNested -and $innerZipCount -gt 0) {
    Write-Information -MessageData ''
    Write-Information -MessageData ("  Inside nested ZIPs:" )
    Write-Information -MessageData ("  {0,-40} {1,8}" -f "  CSVs inside nested ZIPs",    $nestedCsvCount)
    Write-Information -MessageData ("  {0,-40} {1,8}" -f "  Item-level logs in nested",   $nestedItemCount)
    if ($nestedZipErrors -gt 0) {
        Write-Information -MessageData ("  {0,-40} {1,8}" -f "  Nested ZIPs with read errors", $nestedZipErrors)
    }
}

Write-Information -MessageData ''

# --- Per-subfolder summary ---
Write-PTCCSeparator
Write-Information -MessageData ''
Write-Information -MessageData "  PER-SUBFOLDER SUMMARY"
Write-Information -MessageData ''

$byFolder = @($zipDetail | Group-Object -Property { if ($_.Folder) { $_.Folder.Split([char[]]@('\', '/'))[0] } else { '(root)' } })
Write-Information -MessageData ("  {0,-25} {1,6}  {2,8}  {3,8}  {4,10}" -f 'SUBFOLDER', 'ZIPs', 'SUMMARY', 'ITEM LOG', 'TOTAL ENT.')
Write-Information -MessageData ("  " + "-"*65)

foreach ($g in ($byFolder | Sort-Object -Property Name)) {
    $zips     = $g.Count
    $summCsvs = ($g.Group | Measure-Object -Property SummaryCSVs  -Sum).Sum
    $itemCsvs = ($g.Group | Measure-Object -Property ItemLogCSVs  -Sum).Sum
    $entries  = ($g.Group | Measure-Object -Property TotalEntries -Sum).Sum
    Write-Information -MessageData ("  {0,-25} {1,6}  {2,8}  {3,8}  {4,10}" -f $g.Name, $zips, $summCsvs, $itemCsvs, $entries)
}

Write-Information -MessageData ''
Write-Information -MessageData "  To include nested ZIP contents, re-run with -ExtractNested"
Write-Information -MessageData "  To see per-ZIP detail, re-run with -ShowDetail"
Write-Information -MessageData ''

if ($PassThru) { $zipDetail }

# End of Script