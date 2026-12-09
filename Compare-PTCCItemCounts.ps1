#Requires -Version 5.1

<#
.SYNOPSIS
    Summarizes ShareGate CopyList_*.xlsx reports into a per-site item-count comparison, so source
    versus destination completeness can be checked without opening each report by hand.

.DESCRIPTION
    Read-only. Reads every CopyList_*.xlsx under -ReportsRoot (recursively), for example the
    "<date>\<Server>\CopyList_*.xlsx" tree written by a ShareGate list and library copy run. Each
    report's "Data" worksheet has one row per item ShareGate attempted to copy: Type (Library,
    Folder, File, File version, Content, ...), Status (Success, Warning, Error, Skipped), source and
    destination paths.

    Output (Excel), one row per report (one source/destination pair):
      - total items attempted, counts by Type and by Status;
      - CompletionPct = Success / (Total - Skipped). Skipped items are left out of the denominator
        because with ShareGate incremental copies "skipped" usually means "already there";
      - HasErrors and the error count, so problem sites sort to the top.
    Plus an overall summary sheet and, with -IncludeRawErrorDetails, every Error and Warning row.

    This does not count the source independently (that needs a separate inventory of the source
    sites); it reports, for every item ShareGate attempted, how many succeeded, failed or were skipped.

.PARAMETER ReportsRoot
    Root folder searched recursively for CopyList_*.xlsx files.

.PARAMETER OutputPath
    Excel file to write. Default: .\SourceDestItemCounts_<timestamp>.xlsx

.PARAMETER IncludeRawErrorDetails
    Also writes a sheet listing every Error and Warning row (Type, Title, source and destination
    path, Details). Off by default because Details can hold long ShareGate stack traces.

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    .\Compare-PTCCItemCounts.ps1 -ReportsRoot 'D:\Migration\Missing_Items\Reports'

.EXAMPLE
    .\Compare-PTCCItemCounts.ps1 -ReportsRoot 'D:\Migration\Missing_Items\Reports' -IncludeRawErrorDetails -OutputPath '.\ItemCounts.xlsx'

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 or PowerShell 7 (ImportExcel module; installed for the
                  current user if missing)

    Read-only: reads the existing reports and never touches either tenant. The only write is
    the output workbook (an existing file at -OutputPath is replaced).

    Changelog
    2.0.0 (2026-12-09) Renamed from Compare-SourceDestItemCounts.ps1 (ProteconCorp, LLC naming) and
                       made client-neutral (project line removed from the help). Bug fix: the
                       "Other" type count used (if ...) inside parentheses, which PowerShell runs as
                       a command named "if", so every report failed with "Could not parse" and no
                       rows were written; counts now come from one helper. Strict mode, -Version/-v,
                       Write-Information instead of Write-Host, exit code 1 when no report could be
                       read, labelled attribution block.
    1.0.2              CompletionPct sorted descending within each HasErrors group.
    1.0.1              Mixed-direction sort fixed with calculated-property hashtables.
    1.0.0              Initial release.
#>

[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [string]$ReportsRoot,

    [Parameter(ParameterSetName = 'Run')]
    [string]$OutputPath = '',

    [Parameter(ParameterSetName = 'Run')]
    [switch]$IncludeRawErrorDetails,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$ScriptName = 'Compare-PTCCItemCounts'
$ScriptVersion = '2.0.0'
if ($Version) {
    Write-Output "$ScriptName $ScriptVersion"
    return
}

function Get-PTCCCount {
    param([Parameter(Mandatory)][hashtable]$Table, [Parameter(Mandatory)][AllowEmptyString()][string]$Key)
    if ($Table.ContainsKey($Key)) { return [int]$Table[$Key] }
    return 0
}

function Get-PTCCRowValue {
    param([AllowNull()][object]$Row, [Parameter(Mandatory)][string]$Column)
    if ($null -eq $Row) { return $null }
    if ($Row.PSObject.Properties.Name -contains $Column) { return $Row.$Column }
    return $null
}

function Get-PTCCFirstValue {
    param([Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Rows, [Parameter(Mandatory)][string]$Column)
    foreach ($row in $Rows) {
        $value = Get-PTCCRowValue -Row $row -Column $Column
        if ($value) { return $value }
    }
    return $null
}

$started = Get-Date
Write-Information -MessageData "== $ScriptName $ScriptVersion (read-only) =="
Write-Information -MessageData "Started      : $($started.ToString('yyyy-MM-dd HH:mm:ss zzz'))"

if (-not (Test-Path -LiteralPath $ReportsRoot -PathType Container)) {
    Write-Error -Message "ReportsRoot not found: $ReportsRoot" -ErrorAction Continue
    exit 1
}
if (-not $OutputPath) {
    $OutputPath = ".\SourceDestItemCounts_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx"
}
$OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)

if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Information -MessageData 'ImportExcel not found -- installing for the current user...'
    Install-Module -Name ImportExcel -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
}
Import-Module -Name ImportExcel -ErrorAction Stop -WarningAction SilentlyContinue

Write-Information -MessageData "Reports root : $ReportsRoot"
Write-Information -MessageData "Output       : $OutputPath"
Write-Information -MessageData 'Scanning for CopyList_*.xlsx (recursive)...'
$files = @(Get-ChildItem -LiteralPath $ReportsRoot -Recurse -File -Filter 'CopyList_*.xlsx' -ErrorAction SilentlyContinue)
if ($files.Count -eq 0) {
    Write-Error -Message "No CopyList_*.xlsx files found under $ReportsRoot" -ErrorAction Continue
    exit 1
}
Write-Information -MessageData "Found $($files.Count) CopyList report(s)."

# The site-level source and destination URLs are the same on every row of one report, so they are
# taken from the first row that has them.
$siteRows          = [System.Collections.Generic.List[PSObject]]::new()
$errorDetailRows   = [System.Collections.Generic.List[PSObject]]::new()
$overallType       = @{}
$overallStatus     = @{}
$parsedCount       = 0
$failedCount       = 0

foreach ($f in $files) {
    try {
        $wb = Open-ExcelPackage -Path $f.FullName -ErrorAction Stop
        $ws = $wb.Workbook.Worksheets['Data']
        if (-not $ws) {
            Write-Warning -Message "No 'Data' worksheet in $($f.Name) -- skipping."
            Close-ExcelPackage -ExcelPackage $wb -NoSave -ErrorAction SilentlyContinue
            $failedCount++
            continue
        }

        $rows = Import-Excel -ExcelPackage $wb -WorksheetName 'Data' -ErrorAction Stop
        Close-ExcelPackage -ExcelPackage $wb -NoSave -ErrorAction SilentlyContinue

        $rows = @($rows)
        if ($rows.Count -eq 0) {
            Write-Warning -Message "$($f.Name) has no data rows -- skipping."
            $failedCount++
            continue
        }

        $sourceUrl = Get-PTCCFirstValue -Rows $rows -Column 'Source site address'
        $destUrl   = Get-PTCCFirstValue -Rows $rows -Column 'Destination site address'

        $typeCounts   = @{}
        $statusCounts = @{}
        foreach ($r in $rows) {
            $rowType   = [string](Get-PTCCRowValue -Row $r -Column 'Type')
            $rowStatus = [string](Get-PTCCRowValue -Row $r -Column 'Status')
            $t = if ($rowType)   { $rowType }   else { '(blank)' }
            $s = if ($rowStatus) { $rowStatus } else { '(blank)' }
            if (-not $typeCounts.ContainsKey($t))   { $typeCounts[$t] = 0 }
            if (-not $statusCounts.ContainsKey($s)) { $statusCounts[$s] = 0 }
            $typeCounts[$t]++
            $statusCounts[$s]++
            $overallType[$t]     = (Get-PTCCCount -Table $overallType -Key $t) + 1
            $overallStatus[$s]   = (Get-PTCCCount -Table $overallStatus -Key $s) + 1

            if ($IncludeRawErrorDetails -and $rowStatus -in @('Error', 'Warning')) {
                $errorDetailRows.Add([PSCustomObject]@{
                    SourceUrl   = $sourceUrl
                    DestUrl     = $destUrl
                    ReportFile  = $f.Name
                    Status      = $rowStatus
                    Type        = $rowType
                    Title       = Get-PTCCRowValue -Row $r -Column 'Title'
                    SourcePath  = Get-PTCCRowValue -Row $r -Column 'Source path'
                    DestPath    = Get-PTCCRowValue -Row $r -Column 'Destination path'
                    Details     = Get-PTCCRowValue -Row $r -Column 'Details'
                })
            }
        }

        $total       = @($rows).Count
        $successN    = Get-PTCCCount -Table $statusCounts -Key 'Success'
        $errorN      = Get-PTCCCount -Table $statusCounts -Key 'Error'
        $warnN       = Get-PTCCCount -Table $statusCounts -Key 'Warning'
        $skipN       = Get-PTCCCount -Table $statusCounts -Key 'Skipped'
        $libraryN    = Get-PTCCCount -Table $typeCounts -Key 'Library'
        $folderN     = Get-PTCCCount -Table $typeCounts -Key 'Folder'
        $fileN       = Get-PTCCCount -Table $typeCounts -Key 'File'
        $versionN    = Get-PTCCCount -Table $typeCounts -Key 'File version'
        $contentN    = Get-PTCCCount -Table $typeCounts -Key 'Content'
        $denom       = $total - $skipN
        $completionPct = if ($denom -gt 0) { [math]::Round(($successN / $denom) * 100, 1) } else { $null }

        $siteRows.Add([PSCustomObject]@{
            SourceUrl        = $sourceUrl
            DestinationUrl   = $destUrl
            ReportFile       = $f.Name
            ServerFolder     = $f.Directory.Name
            TotalItems       = $total
            Libraries        = $libraryN
            Folders          = $folderN
            Files            = $fileN
            FileVersions     = $versionN
            Content          = $contentN
            Other            = ($total - ($libraryN + $folderN + $fileN + $versionN + $contentN))
            Success          = $successN
            Warnings         = $warnN
            Errors           = $errorN
            Skipped          = $skipN
            CompletionPct    = $completionPct
            HasErrors        = ($errorN -gt 0)
        })
        $parsedCount++
    }
    catch {
        Write-Warning -Message "Could not parse $($f.Name): $($_.Exception.Message)"
        $failedCount++
    }
}

Write-Information -MessageData "Parsed $parsedCount report(s); $failedCount could not be read."
if ($parsedCount -eq 0) {
    Write-Error -Message 'No report could be read; no workbook written.' -ErrorAction Continue
    exit 1
}

# -- Overall summary row --
$overallSuccess = Get-PTCCCount -Table $overallStatus -Key 'Success'
$overallError   = Get-PTCCCount -Table $overallStatus -Key 'Error'
$overallWarn    = Get-PTCCCount -Table $overallStatus -Key 'Warning'
$overallSkip    = Get-PTCCCount -Table $overallStatus -Key 'Skipped'
$overallTotal   = [int](($overallStatus.Values | Measure-Object -Sum).Sum)
$overallDenom   = $overallTotal - $overallSkip
$overallPct     = if ($overallDenom -gt 0) { [math]::Round(($overallSuccess / $overallDenom) * 100, 1) } else { $null }
$sitesWithErrors = @($siteRows | Where-Object -FilterScript { $_.HasErrors }).Count

$summaryRow = [PSCustomObject]@{
    SitesCompared        = $siteRows.Count
    TotalItems           = $overallTotal
    Success              = $overallSuccess
    Warnings             = $overallWarn
    Errors               = $overallError
    Skipped              = $overallSkip
    OverallCompletionPct = $overallPct
    SitesWithErrors      = $sitesWithErrors
}

# -- Write Excel --
if (Test-Path -LiteralPath $OutputPath) { Remove-Item -LiteralPath $OutputPath -Force }

$sorted = @($siteRows | Sort-Object -Property @{Expression = 'HasErrors'; Descending = $true}, @{Expression = 'CompletionPct'; Descending = $true})
$sorted | Export-Excel -Path $OutputPath -WorksheetName 'Per-Site Item Counts' -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow -TableStyle Medium2 -Append
$summaryRow | Export-Excel -Path $OutputPath -WorksheetName 'Overall Summary' -AutoSize -BoldTopRow -Append

if ($IncludeRawErrorDetails -and $errorDetailRows.Count -gt 0) {
    $errorDetailRows | Export-Excel -Path $OutputPath -WorksheetName 'Error-Warning Detail' -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow -TableStyle Medium5 -Append
}

$ended = Get-Date
Write-Information -MessageData 'Done.'
Write-Information -MessageData "Sites compared     : $($siteRows.Count)"
Write-Information -MessageData "Sites with errors  : $sitesWithErrors"
Write-Information -MessageData "Overall completion : $overallPct%"
Write-Information -MessageData "Output             : $OutputPath"
Write-Information -MessageData "Ended        : $($ended.ToString('yyyy-MM-dd HH:mm:ss zzz'))"
Write-Information -MessageData "== $ScriptName $ScriptVersion finished =="

# End of Script
