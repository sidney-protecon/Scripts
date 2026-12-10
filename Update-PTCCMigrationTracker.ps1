#Requires -Version 5.1
<#
.SYNOPSIS
    Aggregates ShareGate migration session reports, reconciles them against a master
    tracking workbook, and produces detailed + executive migration status reports.

.DESCRIPTION
    Update-PTCCMigrationTracker is a project-agnostic tool. It does not
    assume any specific tenant, farm, tab names, or column layout -- every project-specific
    fact is a parameter with a documented, overridable default. Point it at a different
    master workbook and report set on a different engagement and it works the same way.

    It performs three stages:

      1. INGEST  - Streams one or more ShareGate migration session report files (CSV
                   recommended, XLSX supported) produced by Export-Report /
                   Export-PTCCShareGateSessionLogs.ps1. Files are read forward-only, row by
                   row; nothing is fully loaded into memory, so multi-gigabyte reports
                   with millions of item-level rows are practical to process. Column
                   positions are read from each file's own header row, not hardcoded, so
                   the tool tolerates ShareGate adding/removing/reordering report columns.

      2. AGGREGATE - Rolls item-level rows up to two levels: per Session ID, and per
                   source/destination site-address pair (a site may be touched by more
                   than one session, e.g. retries). For each site pair it derives a
                   migration status from the Success/Warning/Error mix of its items,
                   using configurable thresholds.

      3. RECONCILE - Matches aggregated site pairs against one or more tabs in the master
                   workbook (parent sites and subsites are both supported -- pass every
                   tab that should be checked via -MasterListSheetNames). Matched rows are
                   staged for a status-column update; rows with no matching report data
                   are left completely untouched, never overwritten with a guess. Site
                   pairs that appear in the reports but do not match any master-list row
                   are flagged separately as possible mapping/typo issues.

    A known limitation, stated here rather than worked around with a guess: ShareGate's
    per-item log has no explicit "session complete" marker and no per-item byte size in
    this report schema, so this tool cannot report a live "In Progress" state (only what
    a completed, exported session shows), and it reports item COUNTS, not migrated data
    VOLUME (GB/MB). A master-list row with no matching report data is reported as
    "No Report Data Found" and its existing status cell is left alone -- it is not assumed
    to mean "in progress." If byte-level volume reconciliation is required, pair this tool
    with a separate source-vs-destination storage query (e.g. via PnP.PowerShell or
    Microsoft Graph) rather than this report format.

.PARAMETER ReportPath
    One or more paths: individual report files, and/or folders (searched non-recursively
    unless -Recurse is used) containing report files. Matched by extension against
    -ReportFormat.

.PARAMETER Recurse
    Recurse into folders passed via -ReportPath.

.PARAMETER ReportFormat
    'Auto' (default; by file extension), 'Csv', or 'Xlsx'.

.PARAMETER MasterListPath
    Path to the master tracking workbook (.xlsx).

.PARAMETER MasterListSheetNames
    Names of every sheet in the master workbook that lists sites to reconcile (parent
    sites, subsites, pilot sites, etc. -- pass as many as apply). If omitted, every sheet
    is scanned and only those containing a recognizable source/destination URL column
    pair are used automatically.

.PARAMETER SourceUrlColumnPattern
    Wildcard pattern used to find the source-site URL column by header text in each master
    sheet. Default: '*Source*'. Case-insensitive.

.PARAMETER DestinationUrlColumnPattern
    Wildcard pattern used to find the destination-site URL column by header text. Default:
    '*Destination*'.

.PARAMETER StatusColumnName
    Header name of the status column to create/update in each matched master sheet.
    Default: 'Migration Status'.

.PARAMETER FailedThresholdPercent
    Item error rate (0-100) at or above which a site pair is labeled 'Failed' rather than
    'Completed - Partial Failure'. Default: 100 (i.e. only a site with zero successful
    items is called Failed; any success at all is Partial Failure). Lower this if you want
    e.g. "95%+ errors" also treated as effectively failed.

.PARAMETER DetailedReportOutputPath
    Output path for the technical/detailed report workbook.

.PARAMETER ExecutiveReportOutputPath
    Output path for the executive summary report workbook.

.PARAMETER UpdatedMasterListOutputPath
    Output path for the updated master workbook. Never overwrites -MasterListPath unless
    it is passed explicitly as this value as well (in which case a .bak backup is made
    first). Default: "<MasterListPath directory>\<MasterListPath base name>_Updated.xlsx"

.PARAMETER MaxErrorDetailRowsPerSite
    Maximum number of individual error/warning item rows retained (per site pair) for the
    detailed report's error listing. Default: 25. Aggregated counts are always exact and
    are not limited by this value; only the sampled example rows are capped.

.PARAMETER SkipMasterListUpdate
    Produce the detailed and executive reports, but do not write an updated master
    workbook.

.PARAMETER WhatIf
    Parse and aggregate normally, print what would be written (file paths, row counts,
    status changes), but do not write any output files.

.EXAMPLE
    .\Update-PTCCMigrationTracker.ps1 `
        -ReportPath 'C:\Migration\ShareGateSessionLogs' -Recurse `
        -MasterListPath 'C:\Migration\Migration_Plan_Master.xlsx' `
        -MasterListSheetNames 'Site Assignment','Subsite Assignment'

    Aggregates every report file under the log folder and reconciles both the parent-site
    and subsite tabs.

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    .\Update-PTCCMigrationTracker.ps1 -ReportPath 'C:\Reports' `
        -MasterListPath 'C:\Migration\Master.xlsx' -WhatIf

    Preview aggregation results and proposed status changes without writing any files.

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 or PowerShell 7 (ImportExcel for the master workbook and
                  report workbooks; installed for the current user from PSGallery if missing)

    Writes the detailed report, the executive summary and an updated copy of the master workbook
    (a .bak of the master is kept if the updated list is written over it). -WhatIf previews
    without writing files.

    Changelog
    2.0.0 (2026-12-09) Renamed from Update-MigrationTrackerFromShareGateReports.ps1 (ProteconCorp, LLC
                       naming); client file and tab names removed from the example. Bug fixes:
                       a report without one of the optional columns (Entry type, Date, Title,
                       Errors, Details) failed on its first row under strict mode and the whole file
                       was skipped; columns are now read safely, as the "schema-tolerant" help
                       promises. A -MasterListPath given as a bare file name (no folder) stopped
                       with an empty-path error while the default report paths were built. Output
                       paths are made absolute before saving (a relative path was resolved against
                       the process folder), and the master .bak copy is taken whenever the updated
                       list would overwrite the master, however the path is spelled. Report paths
                       resolved without Resolve-Path (precaution for -WhatIf). -MasterListPath must
                       exist. CSV fallback files pass -NoTypeInformation only in Windows
                       PowerShell. Helpers renamed to singular nouns (Read-CsvReportRow,
                       Read-XlsxReportRow). -Version/-v and a labelled attribution block.
                       Aggregation, status rules and report layouts unchanged.
    1.0.0              Initial version. Streaming CSV/XLSX ingestion (schema-tolerant, column
                       positions read from each file's own header), per-session and per-site-pair
                       aggregation, configurable status derivation, multi-sheet master-list
                       reconciliation (parent + subsite tabs), orphan-site detection, detailed +
                       executive report generation, CSV fallback if ImportExcel is unavailable.
#>
[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [string[]]$ReportPath,

    [Parameter()]
    [switch]$Recurse,

    [Parameter()]
    [ValidateSet('Auto', 'Csv', 'Xlsx')]
    [string]$ReportFormat = 'Auto',

    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$MasterListPath,

    [Parameter()]
    [string[]]$MasterListSheetNames,

    [Parameter()]
    [string]$SourceUrlColumnPattern = '*Source*',

    [Parameter()]
    [string]$DestinationUrlColumnPattern = '*Destination*',

    [Parameter()]
    [string]$StatusColumnName = 'Migration Status',

    [Parameter()]
    [ValidateRange(0, 100)]
    [double]$FailedThresholdPercent = 100,

    [Parameter()]
    [string]$DetailedReportOutputPath,

    [Parameter()]
    [string]$ExecutiveReportOutputPath,

    [Parameter()]
    [string]$UpdatedMasterListOutputPath,

    [Parameter()]
    [ValidateRange(1, 1000)]
    [int]$MaxErrorDetailRowsPerSite = 25,

    [Parameter()]
    [switch]$SkipMasterListUpdate,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$ScriptName = 'Update-PTCCMigrationTracker'
$ScriptVersion = '2.0.0'
if ($Version) {
    Write-Output "$ScriptName $ScriptVersion"
    return
}
$csvParams = @{}
if ($PSVersionTable.PSEdition -eq 'Desktop') { $csvParams['NoTypeInformation'] = $true }

# ===========================================================================
# Helper: strict-mode-safe column read (report columns vary by ShareGate version)
# ===========================================================================
function Get-PTCCRowValue {
    param([AllowNull()][object]$Row, [Parameter(Mandatory)][string]$Column)
    if ($null -eq $Row) { return $null }
    if ($Row.PSObject.Properties.Name -contains $Column) { return $Row.$Column }
    return $null
}

# ===========================================================================
# Helper: Excel column letter -> 1-based index
# ===========================================================================
function ConvertFrom-ExcelColumnLetter {
    param([Parameter(Mandatory)][string]$CellReference)
    $letters = ($CellReference -replace '\d', '')
    $col = 0
    foreach ($ch in $letters.ToCharArray()) {
        $col = $col * 26 + ([int][char]::ToUpper($ch) - [int][char]'A' + 1)
    }
    return $col
}

# ===========================================================================
# Helper: stream rows out of a ShareGate CSV report
# ===========================================================================
function Read-CsvReportRow {
    param([Parameter(Mandatory)][string]$Path)

    Add-Type -AssemblyName Microsoft.VisualBasic
    $parser = New-Object Microsoft.VisualBasic.FileIO.TextFieldParser($Path)
    $parser.TextFieldType = [Microsoft.VisualBasic.FileIO.FieldType]::Delimited
    $parser.SetDelimiters(',')
    $parser.HasFieldsEnclosedInQuotes = $true
    $parser.TrimWhiteSpace = $false

    try {
        if ($parser.EndOfData) { return }
        $header = $parser.ReadFields()
        while (-not $parser.EndOfData) {
            $fields = $parser.ReadFields()
            $row = [ordered]@{}
            for ($i = 0; $i -lt $header.Count; $i++) {
                $row[$header[$i]] = if ($i -lt $fields.Count) { $fields[$i] } else { $null }
            }
            [PSCustomObject]$row
        }
    }
    finally {
        $parser.Close()
    }
}

# ===========================================================================
# Helper: stream rows out of a ShareGate XLSX report ("Data" sheet, or first
# sheet if not found). Handles the real-world case (confirmed against sample
# ShareGate exports) where the worksheet's <dimension> tag is not trustworthy
# and a DOM/whole-sheet reader either mis-reads the sheet as empty or must
# load the entire file into memory. This reads forward-only and never holds
# more than one row in memory.
# ===========================================================================
function Read-XlsxReportRow {
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter()][string]$PreferredSheetName = 'Data'
    )

    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
    Add-Type -AssemblyName WindowsBase -ErrorAction SilentlyContinue

    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $wbEntry = $zip.GetEntry('xl/workbook.xml')
        $relsEntry = $zip.GetEntry('xl/_rels/workbook.xml.rels')
        if (-not $wbEntry -or -not $relsEntry) {
            throw "'$Path' does not look like a valid .xlsx package (missing workbook.xml or its relationships)."
        }

        [xml]$wbXml = (New-Object System.IO.StreamReader($wbEntry.Open())).ReadToEnd()
        [xml]$relsXml = (New-Object System.IO.StreamReader($relsEntry.Open())).ReadToEnd()

        $nsWb = New-Object System.Xml.XmlNamespaceManager($wbXml.NameTable)
        $nsWb.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
        $nsWb.AddNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')

        $sheetNodes = $wbXml.SelectNodes('//x:sheets/x:sheet', $nsWb)
        $targetSheet = $sheetNodes | Where-Object { $_.name -eq $PreferredSheetName } | Select-Object -First 1
        if (-not $targetSheet) {
            $targetSheet = $sheetNodes | Select-Object -First 1
            Write-Verbose "Sheet '$PreferredSheetName' not found in '$Path'; using first sheet '$($targetSheet.name)' instead."
        }
        $rId = $targetSheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')

        $nsRels = New-Object System.Xml.XmlNamespaceManager($relsXml.NameTable)
        $nsRels.AddNamespace('rel', 'http://schemas.openxmlformats.org/package/2006/relationships')
        $relNode = $relsXml.SelectSingleNode("//rel:Relationship[@Id='$rId']", $nsRels)
        if (-not $relNode) {
            throw "Could not resolve worksheet relationship '$rId' in '$Path'."
        }
        $target = $relNode.Target
        $sheetPartName = if ($target.StartsWith('/')) { $target.TrimStart('/') } else { "xl/$target" }

        # Shared strings table (present when Excel/other writers de-duplicate
        # text). ShareGate's own exports observed so far use inline formula
        # strings (t="str") and do not need this, but it is supported here
        # for robustness against other producers/edited copies.
        $sharedStrings = @()
        $ssEntry = $zip.GetEntry('xl/sharedStrings.xml')
        if ($ssEntry) {
            [xml]$ssXml = (New-Object System.IO.StreamReader($ssEntry.Open())).ReadToEnd()
            $nsSs = New-Object System.Xml.XmlNamespaceManager($ssXml.NameTable)
            $nsSs.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
            $siNodes = $ssXml.SelectNodes('//x:si', $nsSs)
            $sharedStrings = New-Object 'System.Collections.Generic.List[string]'
            foreach ($si in $siNodes) {
                $sharedStrings.Add(($si.InnerText))
            }
        }

        $sheetEntry = $zip.GetEntry($sheetPartName)
        if (-not $sheetEntry) {
            throw "Worksheet part '$sheetPartName' referenced by '$Path' does not exist in the package."
        }

        $stream = $sheetEntry.Open()
        $settings = New-Object System.Xml.XmlReaderSettings
        $settings.IgnoreWhitespace = $true
        $reader = [System.Xml.XmlReader]::Create($stream, $settings)

        $header = $null
        $rowNumber = 0

        while ($reader.Read()) {
            if ($reader.NodeType -eq [System.Xml.XmlNodeType]::Element -and $reader.LocalName -eq 'row') {
                $rowNumber++
                $values = New-Object 'System.Collections.Generic.List[object]'
                $rowSubtree = $reader.ReadSubtree()
                $rowSubtree.Read()  # move onto <row>
                while ($rowSubtree.Read()) {
                    if ($rowSubtree.NodeType -eq [System.Xml.XmlNodeType]::Element -and $rowSubtree.LocalName -eq 'c') {
                        $cellRef = $rowSubtree.GetAttribute('r')
                        $cellType = $rowSubtree.GetAttribute('t')
                        $colIndex = if ($cellRef) { ConvertFrom-ExcelColumnLetter -CellReference $cellRef } else { $values.Count + 1 }
                        while ($values.Count -lt ($colIndex - 1)) { $values.Add($null) }

                        $cellVal = $null
                        $cellSubtree = $rowSubtree.ReadSubtree()
                        while ($cellSubtree.Read()) {
                            if ($cellSubtree.NodeType -eq [System.Xml.XmlNodeType]::Element -and $cellSubtree.LocalName -eq 'v') {
                                $cellVal = $cellSubtree.ReadElementContentAsString()
                            }
                            elseif ($cellSubtree.NodeType -eq [System.Xml.XmlNodeType]::Element -and $cellSubtree.LocalName -eq 'is') {
                                $cellVal = $cellSubtree.ReadInnerXml() -replace '<[^>]+>', ''
                            }
                        }
                        $cellSubtree.Dispose()

                        if ($cellType -eq 's' -and $cellVal -and $sharedStrings.Count -gt 0) {
                            $idx = 0
                            if ([int]::TryParse($cellVal, [ref]$idx) -and $idx -ge 0 -and $idx -lt $sharedStrings.Count) {
                                $cellVal = $sharedStrings[$idx]
                            }
                        }
                        $values.Add($cellVal)
                    }
                }
                $rowSubtree.Dispose()

                if ($rowNumber -eq 1) {
                    $header = @($values | ForEach-Object { if ($_) { $_ } else { "Column$($values.IndexOf($_) + 1)" } })
                }
                else {
                    $row = [ordered]@{}
                    for ($i = 0; $i -lt $header.Count; $i++) {
                        $row[$header[$i]] = if ($i -lt $values.Count) { $values[$i] } else { $null }
                    }
                    [PSCustomObject]$row
                }
            }
        }
        $reader.Close()
        $stream.Close()
    }
    finally {
        $zip.Dispose()
    }
}

# ===========================================================================
# Helper: normalize a site URL for matching (trim, strip trailing slash,
# lowercase). Never used for display -- only for comparison.
# ===========================================================================
function Get-NormalizedUrl {
    param([string]$Url)
    if ([string]::IsNullOrWhiteSpace($Url)) { return '' }
    return ($Url.Trim().TrimEnd('/')).ToLowerInvariant()
}

# ===========================================================================
# Helper: derive a status label from item status counts
# ===========================================================================
function Get-DerivedStatus {
    param(
        [int]$SuccessCount,
        [int]$WarningCount,
        [int]$ErrorCount,
        [double]$FailedThresholdPercent
    )
    $total = $SuccessCount + $WarningCount + $ErrorCount
    if ($total -eq 0) {
        return 'No Items Logged'
    }
    $errorRate = ($ErrorCount / $total) * 100
    if ($ErrorCount -eq 0 -and $WarningCount -eq 0) {
        return 'Completed'
    }
    if ($ErrorCount -eq 0 -and $WarningCount -gt 0) {
        return 'Completed - Warnings'
    }
    if ($errorRate -ge $FailedThresholdPercent) {
        return 'Failed'
    }
    return 'Completed - Partial Failure'
}

# ===========================================================================
# Preflight
# ===========================================================================
Write-Information "======================================================" -InformationAction Continue
Write-Information "$ScriptName v$ScriptVersion" -InformationAction Continue
Write-Information "Mode: $(if ($WhatIfPreference) { 'Preview (-WhatIf)' } else { 'Live' })" -InformationAction Continue
Write-Information "======================================================" -InformationAction Continue

if (-not (Test-Path -LiteralPath $MasterListPath)) {
    throw "Master list not found: $MasterListPath"
}

$MasterListPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($MasterListPath)
if (-not $DetailedReportOutputPath) {
    $DetailedReportOutputPath = Join-Path (Split-Path $MasterListPath -Parent) 'Migration_Detailed_Report.xlsx'
}
if (-not $ExecutiveReportOutputPath) {
    $ExecutiveReportOutputPath = Join-Path (Split-Path $MasterListPath -Parent) 'Migration_Executive_Summary.xlsx'
}
if (-not $UpdatedMasterListOutputPath) {
    $base = [System.IO.Path]::GetFileNameWithoutExtension($MasterListPath)
    $UpdatedMasterListOutputPath = Join-Path (Split-Path $MasterListPath -Parent) "${base}_Updated.xlsx"
}
$DetailedReportOutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($DetailedReportOutputPath)
$ExecutiveReportOutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExecutiveReportOutputPath)
$UpdatedMasterListOutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($UpdatedMasterListOutputPath)

$haveImportExcel = $false
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Information "ImportExcel module not found. Attempting install for current user from PSGallery..." -InformationAction Continue
    try {
        Install-Module -Name ImportExcel -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        $haveImportExcel = $true
    }
    catch {
        Write-Warning "Could not install ImportExcel ($($_.Exception.Message)). Report and master-list output will fall back to CSV files instead of formatted .xlsx workbooks."
    }
}
else {
    $haveImportExcel = $true
}
if ($haveImportExcel) {
    Import-Module ImportExcel -ErrorAction Stop
}

# ===========================================================================
# Resolve report files
# ===========================================================================
$reportFiles = New-Object 'System.Collections.Generic.List[string]'
foreach ($p in $ReportPath) {
    if (Test-Path -LiteralPath $p -PathType Container) {
        $patterns = switch ($ReportFormat) {
            'Csv' { @('*.csv') }
            'Xlsx' { @('*.xlsx') }
            default { @('*.csv', '*.xlsx') }
        }
        foreach ($pattern in $patterns) {
            Get-ChildItem -LiteralPath $p -Filter $pattern -File -Recurse:$Recurse |
                ForEach-Object { $reportFiles.Add($_.FullName) }
        }
    }
    elseif (Test-Path -LiteralPath $p -PathType Leaf) {
        $reportFiles.Add([string]$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($p))
    }
    else {
        Write-Warning "Report path not found, skipping: $p"
    }
}
$reportFiles = @($reportFiles | Select-Object -Unique)

if ($reportFiles.Count -eq 0) {
    throw "No report files were resolved from -ReportPath. Nothing to process."
}
Write-Information "Resolved $($reportFiles.Count) report file(s) to process." -InformationAction Continue

# ===========================================================================
# Ingest + aggregate
# ===========================================================================
$bySession = @{}
$bySitePair = @{}
$totalRowsProcessed = 0
$filesProcessed = 0
$fileErrors = New-Object 'System.Collections.Generic.List[string]'

$fileIndex = 0
foreach ($file in $reportFiles) {
    $fileIndex++
    Write-Progress -Activity 'Ingesting ShareGate reports' -Status "$file ($fileIndex of $($reportFiles.Count))" `
        -PercentComplete ([math]::Min(99, [int](($fileIndex - 1) / $reportFiles.Count * 100)))

    $ext = [System.IO.Path]::GetExtension($file).TrimStart('.').ToLowerInvariant()
    $effectiveFormat = if ($ReportFormat -ne 'Auto') { $ReportFormat.ToLowerInvariant() } else { $ext }

    $rowIterator = $null
    try {
        $rowIterator = switch ($effectiveFormat) {
            'csv' { Read-CsvReportRow -Path $file }
            'xlsx' { Read-XlsxReportRow -Path $file -PreferredSheetName 'Data' }
            default {
                Write-Warning "Unrecognized report format for '$file' (extension '.$ext'); skipping."
                @()
            }
        }
    }
    catch {
        $msg = "Failed to open/parse '$file': $($_.Exception.Message)"
        Write-Warning $msg
        $fileErrors.Add($msg)
        continue
    }

    $rowsThisFile = 0
    try {
        foreach ($row in $rowIterator) {
            $rowsThisFile++
            $totalRowsProcessed++
            if (($rowsThisFile % 50000) -eq 0) {
                Write-Progress -Activity 'Ingesting ShareGate reports' -Status "$file : $rowsThisFile row(s)" `
                    -PercentComplete ([math]::Min(99, [int](($fileIndex - 1) / $reportFiles.Count * 100)))
            }

            $status = [string](Get-PTCCRowValue -Row $row -Column 'Status')
            $sessionId = [string](Get-PTCCRowValue -Row $row -Column 'Session ID')
            $srcSite = Get-NormalizedUrl ([string](Get-PTCCRowValue -Row $row -Column 'Source site address'))
            $dstSite = Get-NormalizedUrl ([string](Get-PTCCRowValue -Row $row -Column 'Destination site address'))
            $itemType = [string](Get-PTCCRowValue -Row $row -Column 'Type')
            $entryType = [string](Get-PTCCRowValue -Row $row -Column 'Entry type')
            $dateVal = Get-PTCCRowValue -Row $row -Column 'Date'

            if ([string]::IsNullOrWhiteSpace($sessionId)) { continue }

            if (-not $bySession.ContainsKey($sessionId)) {
                $bySession[$sessionId] = [PSCustomObject]@{
                    SessionId      = $sessionId
                    SourceSite     = $srcSite
                    DestinationSite = $dstSite
                    SuccessCount   = 0
                    WarningCount   = 0
                    ErrorCount     = 0
                    OtherCount     = 0
                    TypeCounts     = @{}
                    FirstSeenFile  = $file
                }
            }
            $sess = $bySession[$sessionId]
            if (-not $srcSite -and -not $sess.SourceSite) { }  # keep first non-empty
            if ($srcSite -and -not $sess.SourceSite) { $sess.SourceSite = $srcSite }
            if ($dstSite -and -not $sess.DestinationSite) { $sess.DestinationSite = $dstSite }

            switch ($status) {
                'Success' { $sess.SuccessCount++ }
                'Warning' { $sess.WarningCount++ }
                'Error'   { $sess.ErrorCount++ }
                default   { $sess.OtherCount++ }
            }
            if ($itemType) {
                if (-not $sess.TypeCounts.ContainsKey($itemType)) { $sess.TypeCounts[$itemType] = 0 }
                $sess.TypeCounts[$itemType]++
            }

            if ($srcSite -or $dstSite) {
                $pairKey = "$srcSite|$dstSite"
                if (-not $bySitePair.ContainsKey($pairKey)) {
                    $bySitePair[$pairKey] = [PSCustomObject]@{
                        SourceSite      = $srcSite
                        DestinationSite = $dstSite
                        SuccessCount    = 0
                        WarningCount    = 0
                        ErrorCount      = 0
                        OtherCount      = 0
                        SessionIds      = New-Object 'System.Collections.Generic.HashSet[string]'
                        FirstDate       = $dateVal
                        LastDate        = $dateVal
                        ErrorSamples    = New-Object 'System.Collections.Generic.List[object]'
                    }
                }
                $pair = $bySitePair[$pairKey]
                [void]$pair.SessionIds.Add($sessionId)
                switch ($status) {
                    'Success' { $pair.SuccessCount++ }
                    'Warning' { $pair.WarningCount++ }
                    'Error'   { $pair.ErrorCount++ }
                    default   { $pair.OtherCount++ }
                }
                if ($status -eq 'Error' -and $pair.ErrorSamples.Count -lt $MaxErrorDetailRowsPerSite) {
                    $pair.ErrorSamples.Add([PSCustomObject]@{
                        Title    = Get-PTCCRowValue -Row $row -Column 'Title'
                        Type     = $itemType
                        EntryType = $entryType
                        Errors   = Get-PTCCRowValue -Row $row -Column 'Errors'
                        Details  = Get-PTCCRowValue -Row $row -Column 'Details'
                        Date     = $dateVal
                    })
                }
            }
        }
        $filesProcessed++
        Write-Verbose "Processed $rowsThisFile row(s) from '$file'."
    }
    catch {
        $msg = "Error while streaming '$file' after $rowsThisFile row(s): $($_.Exception.Message)"
        Write-Warning $msg
        $fileErrors.Add($msg)
    }
}
Write-Progress -Activity 'Ingesting ShareGate reports' -Completed

Write-Information "Ingest complete: $filesProcessed of $($reportFiles.Count) file(s) processed, $totalRowsProcessed total row(s), $($bySession.Count) session(s), $($bySitePair.Count) distinct site pair(s)." -InformationAction Continue
if ($fileErrors.Count -gt 0) {
    Write-Warning "$($fileErrors.Count) file(s) had errors during ingest. See warnings above; these files were partially or fully skipped."
}

# Derive status per site pair
foreach ($key in @($bySitePair.Keys)) {
    $pair = $bySitePair[$key]
    $status = Get-DerivedStatus -SuccessCount $pair.SuccessCount -WarningCount $pair.WarningCount `
        -ErrorCount $pair.ErrorCount -FailedThresholdPercent $FailedThresholdPercent
    Add-Member -InputObject $pair -MemberType NoteProperty -Name DerivedStatus -Value $status -Force
    Add-Member -InputObject $pair -MemberType NoteProperty -Name TotalItems `
        -Value ($pair.SuccessCount + $pair.WarningCount + $pair.ErrorCount + $pair.OtherCount) -Force
}

# ===========================================================================
# Reconcile against master list
# ===========================================================================
if (-not $haveImportExcel) {
    throw "ImportExcel is required to read/write the master workbook and could not be installed. Install it manually (Install-Module ImportExcel -Scope CurrentUser) and re-run."
}

$masterWb = Open-ExcelPackage -Path $MasterListPath

$sheetsToScan = if ($MasterListSheetNames) {
    $MasterListSheetNames
}
else {
    $masterWb.Workbook.Worksheets | ForEach-Object { $_.Name }
}

$matchedRows = New-Object 'System.Collections.Generic.List[object]'
$unmatchedMasterRows = New-Object 'System.Collections.Generic.List[object]'
$claimedPairKeys = New-Object 'System.Collections.Generic.HashSet[string]'

foreach ($sheetName in $sheetsToScan) {
    $ws = $masterWb.Workbook.Worksheets[$sheetName]
    if (-not $ws) {
        Write-Warning "Sheet '$sheetName' not found in master workbook; skipping."
        continue
    }
    $usedRange = $ws.Dimension
    if (-not $usedRange) { continue }

    $headerRow = 1
    $headers = @{}
    for ($c = $usedRange.Start.Column; $c -le $usedRange.End.Column; $c++) {
        $h = [string]$ws.Cells[$headerRow, $c].Text
        if (-not [string]::IsNullOrWhiteSpace($h)) { $headers[$h.Trim()] = $c }
    }

    $srcCol = ($headers.Keys | Where-Object { $_ -like $SourceUrlColumnPattern } | Select-Object -First 1)
    $dstCol = ($headers.Keys | Where-Object { $_ -like $DestinationUrlColumnPattern } | Select-Object -First 1)

    if (-not $srcCol -and -not $dstCol) {
        if ($MasterListSheetNames) {
            Write-Warning "Sheet '$sheetName' has no column matching -SourceUrlColumnPattern ('$SourceUrlColumnPattern') or -DestinationUrlColumnPattern ('$DestinationUrlColumnPattern'); skipping reconciliation for this sheet."
        }
        continue
    }
    Write-Information "Reconciling sheet '$sheetName' (Source column: '$srcCol', Destination column: '$dstCol')..." -InformationAction Continue

    $statusCol = $headers[$StatusColumnName]
    if (-not $statusCol) {
        $statusCol = $usedRange.End.Column + 1
        if ($PSCmdlet.ShouldProcess("$sheetName!$($statusCol)$headerRow", "Add '$StatusColumnName' column")) {
            $ws.Cells[$headerRow, $statusCol].Value = $StatusColumnName
        }
    }

    for ($r = $headerRow + 1; $r -le $usedRange.End.Row; $r++) {
        $srcVal = if ($srcCol) { Get-NormalizedUrl ([string]$ws.Cells[$r, $headers[$srcCol]].Text) } else { '' }
        $dstVal = if ($dstCol) { Get-NormalizedUrl ([string]$ws.Cells[$r, $headers[$dstCol]].Text) } else { '' }
        if (-not $srcVal -and -not $dstVal) { continue }

        $pairKey = "$srcVal|$dstVal"
        $pair = $bySitePair[$pairKey]
        if (-not $pair -and $srcVal) {
            # Fall back to source-only match in case destination wasn't provisioned/logged yet
            $altKey = $bySitePair.Keys | Where-Object { $_.StartsWith("$srcVal|") } | Select-Object -First 1
            if ($altKey) { $pair = $bySitePair[$altKey]; $pairKey = $altKey }
        }

        if ($pair) {
            [void]$claimedPairKeys.Add($pairKey)
            if ($PSCmdlet.ShouldProcess("$sheetName!Row$r", "Set '$StatusColumnName' = '$($pair.DerivedStatus)'")) {
                $ws.Cells[$r, $statusCol].Value = $pair.DerivedStatus
            }
            $matchedRows.Add([PSCustomObject]@{
                Sheet          = $sheetName
                Row            = $r
                SourceSite     = $srcVal
                DestinationSite = $dstVal
                DerivedStatus  = $pair.DerivedStatus
                SuccessCount   = $pair.SuccessCount
                WarningCount   = $pair.WarningCount
                ErrorCount     = $pair.ErrorCount
                TotalItems     = $pair.TotalItems
                SessionCount   = $pair.SessionIds.Count
            })
        }
        else {
            $unmatchedMasterRows.Add([PSCustomObject]@{
                Sheet          = $sheetName
                Row            = $r
                SourceSite     = $srcVal
                DestinationSite = $dstVal
                Reason         = 'No Report Data Found'
            })
        }
    }
}

$orphanSitePairs = @($bySitePair.GetEnumerator() | Where-Object { -not $claimedPairKeys.Contains($_.Key) } | ForEach-Object {
    [PSCustomObject]@{
        SourceSite      = $_.Value.SourceSite
        DestinationSite = $_.Value.DestinationSite
        DerivedStatus   = $_.Value.DerivedStatus
        TotalItems      = $_.Value.TotalItems
        SessionCount    = $_.Value.SessionIds.Count
    }
})

Write-Information "Reconciliation: $($matchedRows.Count) master row(s) matched to report data, $($unmatchedMasterRows.Count) master row(s) with no report data, $($orphanSitePairs.Count) site pair(s) in reports not found in any scanned master sheet." -InformationAction Continue

# ===========================================================================
# Write updated master list
# ===========================================================================
if (-not $SkipMasterListUpdate) {
    if ($WhatIfPreference) {
        Write-Information "[-WhatIf] Would write updated master list to: $UpdatedMasterListOutputPath" -InformationAction Continue
        Close-ExcelPackage $masterWb -NoSave
    }
    else {
        if ([string]::Equals($UpdatedMasterListOutputPath, $MasterListPath, [System.StringComparison]::OrdinalIgnoreCase)) {
            Copy-Item -LiteralPath $MasterListPath -Destination "$MasterListPath.bak" -Force
        }
        $masterWb.SaveAs($UpdatedMasterListOutputPath)
        Write-Information "Updated master list written to: $UpdatedMasterListOutputPath" -InformationAction Continue
    }
}
else {
    Close-ExcelPackage $masterWb -NoSave
    Write-Information "-SkipMasterListUpdate set; master workbook not modified." -InformationAction Continue
}

# ===========================================================================
# Detailed technical report
# ===========================================================================
$sitePairSummary = @($bySitePair.Values | Sort-Object DerivedStatus, SourceSite | Select-Object `
    SourceSite, DestinationSite, DerivedStatus, SuccessCount, WarningCount, ErrorCount, OtherCount, TotalItems, `
    @{N = 'SessionCount'; E = { $_.SessionIds.Count } }, FirstDate, LastDate)

$sessionSummary = @($bySession.Values | Sort-Object SessionId | Select-Object `
    SessionId, SourceSite, DestinationSite, SuccessCount, WarningCount, ErrorCount, OtherCount)

$errorDetail = @($bySitePair.Values | Where-Object { $_.ErrorSamples.Count -gt 0 } | ForEach-Object {
    $src = $_.SourceSite; $dst = $_.DestinationSite
    $_.ErrorSamples | ForEach-Object {
        [PSCustomObject]@{
            SourceSite      = $src
            DestinationSite = $dst
            Title           = $_.Title
            Type            = $_.Type
            EntryType       = $_.EntryType
            Errors          = $_.Errors
            Date            = $_.Date
        }
    }
})

$runMeta = [PSCustomObject]@{
    GeneratedUtc         = (Get-Date).ToUniversalTime().ToString('o')
    ScriptVersion        = $ScriptVersion
    ReportFilesResolved  = $reportFiles.Count
    ReportFilesProcessed = $filesProcessed
    ReportFilesFailed    = $fileErrors.Count
    TotalItemRowsProcessed = $totalRowsProcessed
    SessionsSeen         = $bySession.Count
    SitePairsSeen        = $bySitePair.Count
    MasterListPath       = $MasterListPath
    MasterSheetsScanned  = ($sheetsToScan -join '; ')
    Note                 = 'Item counts, not migrated data volume (GB/MB) -- this report schema has no per-item size column. "No Report Data Found" means no matching session was found in the supplied reports; it does not imply in-progress or not-started status.'
}

if ($haveImportExcel -and -not $WhatIfPreference) {
    Remove-Item -LiteralPath $DetailedReportOutputPath -ErrorAction SilentlyContinue
    $runMeta | Export-Excel -Path $DetailedReportOutputPath -WorksheetName 'Run Info' -AutoSize -BoldTopRow
    $sitePairSummary | Export-Excel -Path $DetailedReportOutputPath -WorksheetName 'Site Summary' -AutoSize -BoldTopRow -FreezeTopRow -TableName 'SiteSummary' `
        -ConditionalText $(
            New-ConditionalText -Text 'Failed' -BackgroundColor LightPink
            New-ConditionalText -Text 'Completed - Partial Failure' -BackgroundColor LightYellow
            New-ConditionalText -Text 'Completed' -BackgroundColor LightGreen
        )
    $sessionSummary | Export-Excel -Path $DetailedReportOutputPath -WorksheetName 'Session Summary' -AutoSize -BoldTopRow -FreezeTopRow -TableName 'SessionSummary'
    if ($errorDetail.Count -gt 0) {
        $errorDetail | Export-Excel -Path $DetailedReportOutputPath -WorksheetName 'Error Detail (sampled)' -AutoSize -BoldTopRow -FreezeTopRow -TableName 'ErrorDetail'
    }
    if ($matchedRows.Count -gt 0) {
        $matchedRows | Export-Excel -Path $DetailedReportOutputPath -WorksheetName 'Master List Matches' -AutoSize -BoldTopRow -FreezeTopRow -TableName 'MasterMatches'
    }
    if ($unmatchedMasterRows.Count -gt 0) {
        $unmatchedMasterRows | Export-Excel -Path $DetailedReportOutputPath -WorksheetName 'No Report Data' -AutoSize -BoldTopRow -FreezeTopRow -TableName 'NoReportData'
    }
    if ($orphanSitePairs.Count -gt 0) {
        $orphanSitePairs | Export-Excel -Path $DetailedReportOutputPath -WorksheetName 'Unmapped In Reports' -AutoSize -BoldTopRow -FreezeTopRow -TableName 'OrphanSitePairs'
    }
    Write-Information "Detailed report written to: $DetailedReportOutputPath" -InformationAction Continue
}
elseif (-not $WhatIfPreference) {
    $csvBase = [System.IO.Path]::GetFileNameWithoutExtension($DetailedReportOutputPath)
    $csvDir = Split-Path $DetailedReportOutputPath -Parent
    $sitePairSummary | Export-Csv -LiteralPath (Join-Path $csvDir "$csvBase-SiteSummary.csv") @csvParams
    $sessionSummary | Export-Csv -LiteralPath (Join-Path $csvDir "$csvBase-SessionSummary.csv") @csvParams
    if ($errorDetail.Count -gt 0) { $errorDetail | Export-Csv -LiteralPath (Join-Path $csvDir "$csvBase-ErrorDetail.csv") @csvParams }
    Write-Information "ImportExcel unavailable -- wrote CSV fallback files alongside: $DetailedReportOutputPath" -InformationAction Continue
}
else {
    Write-Information "[-WhatIf] Would write detailed report to: $DetailedReportOutputPath ($($sitePairSummary.Count) site row(s), $($sessionSummary.Count) session row(s), $($errorDetail.Count) sampled error row(s))" -InformationAction Continue
}

# ===========================================================================
# Executive summary report
# ===========================================================================
$statusCounts = $bySitePair.Values | Group-Object DerivedStatus | Select-Object Name, Count
$totalSitesTracked = $matchedRows.Count + $unmatchedMasterRows.Count
$kpi = [PSCustomObject]@{
    'Sites tracked in master list'        = $totalSitesTracked
    'Sites with matching report data'     = $matchedRows.Count
    'Sites with no report data found'     = $unmatchedMasterRows.Count
    'Sites completed successfully'        = @($matchedRows | Where-Object DerivedStatus -eq 'Completed').Count
    'Sites completed with warnings only'  = @($matchedRows | Where-Object DerivedStatus -eq 'Completed - Warnings').Count
    'Sites with partial failures'         = @($matchedRows | Where-Object DerivedStatus -eq 'Completed - Partial Failure').Count
    'Sites fully failed'                  = @($matchedRows | Where-Object DerivedStatus -eq 'Failed').Count
    'Percent of tracked sites reported'   = if ($totalSitesTracked -gt 0) { [math]::Round(($matchedRows.Count / $totalSitesTracked) * 100, 1) } else { 0 }
    'Report generated'                    = (Get-Date).ToString('yyyy-MM-dd HH:mm')
}

$topFailures = @($matchedRows | Where-Object { $_.DerivedStatus -in @('Failed', 'Completed - Partial Failure') } |
    Sort-Object ErrorCount -Descending | Select-Object -First 10 SourceSite, DestinationSite, DerivedStatus, ErrorCount, TotalItems)

if ($haveImportExcel -and -not $WhatIfPreference) {
    Remove-Item -LiteralPath $ExecutiveReportOutputPath -ErrorAction SilentlyContinue
    $kpi | Export-Excel -Path $ExecutiveReportOutputPath -WorksheetName 'Executive Summary' -AutoSize -BoldTopRow
    $statusCounts | Export-Excel -Path $ExecutiveReportOutputPath -WorksheetName 'Executive Summary' -StartRow 4 -AutoSize -BoldTopRow -TableName 'StatusCounts'
    if ($topFailures.Count -gt 0) {
        $topFailures | Export-Excel -Path $ExecutiveReportOutputPath -WorksheetName 'Top Failures' -AutoSize -BoldTopRow -FreezeTopRow -TableName 'TopFailures'
    }
    Write-Information "Executive summary written to: $ExecutiveReportOutputPath" -InformationAction Continue
}
elseif (-not $WhatIfPreference) {
    $csvBase = [System.IO.Path]::GetFileNameWithoutExtension($ExecutiveReportOutputPath)
    $csvDir = Split-Path $ExecutiveReportOutputPath -Parent
    $kpi | Export-Csv -LiteralPath (Join-Path $csvDir "$csvBase-KPI.csv") @csvParams
    Write-Information "ImportExcel unavailable -- wrote CSV fallback KPI file alongside: $ExecutiveReportOutputPath" -InformationAction Continue
}
else {
    Write-Information "[-WhatIf] Would write executive summary to: $ExecutiveReportOutputPath" -InformationAction Continue
}

[PSCustomObject]@{
    FilesProcessed       = $filesProcessed
    FilesFailed          = $fileErrors.Count
    RowsProcessed        = $totalRowsProcessed
    SitePairsSeen        = $bySitePair.Count
    MasterRowsMatched    = $matchedRows.Count
    MasterRowsUnmatched  = $unmatchedMasterRows.Count
    OrphanSitePairs      = $orphanSitePairs.Count
    DetailedReportPath   = $DetailedReportOutputPath
    ExecutiveReportPath  = $ExecutiveReportOutputPath
    UpdatedMasterListPath = if ($SkipMasterListUpdate) { $null } else { $UpdatedMasterListOutputPath }
}

# End of Script
