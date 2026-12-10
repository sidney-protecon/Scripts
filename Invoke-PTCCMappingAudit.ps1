#Requires -Version 5.1
<#
.SYNOPSIS
    Audits a source-to-destination site/URL mapping workbook (any migration
    project) for duplicates, format problems, cross-tab conflicts, and other
    known-risk patterns, and writes a formatted Excel findings report.

.DESCRIPTION
    Point this at any workbook that has one or more worksheets carrying a
    Source URL column and a Destination URL column (column names are
    detected automatically from a configurable candidate list, so it does
    not need to match any specific project's naming) and it runs a battery
    of checks:

    STRUCTURAL / WORKBOOK HEALTH
      - Used-range bloat: a worksheet whose declared dimension extends far
        past its real last data row (a common, invisible-in-Excel artifact
        that can make a naive read take an unbounded amount of time, or
        silently pull in thousands of blank rows downstream). Every read is
        capped at -WorksheetMaxRows for exactly this reason.
      - Which columns were actually matched for Source/Destination/Title on
        each audited worksheet, so column auto-detection is itself
        auditable rather than a silent guess.

    PER-ROW DATA QUALITY
      - Blank/missing Source or Destination
      - Source/Destination URL format: unparseable, wrong scheme, no host,
        embedded whitespace (the single most damaging pattern found in the
        real-world case this script is based on -- about a quarter of one
        project's subsite rows were unusable for exactly this reason), disallowed
        characters in the path, excessive length
      - Source domain / Destination domain outside an allow-list, when one
        is supplied (catches a row accidentally pointed at the wrong
        environment/tenant)
      - Destination managed path not in the expected set (e.g. catches
        "/siets/" vs "/sites/" -- a one-character typo that silently
        breaks that one destination)
      - Destination's site-name segment matching a platform-reserved word
        (e.g. "forms", "_layouts") that cannot legally be a site name
      - Source exactly equal to Destination (usually a copy-paste error)
      - Exact duplicate rows (Title + Source + Destination all identical)

    UNIQUENESS AND CROSS-TAB CONSISTENCY
      - Duplicate Source URLs within a worksheet
      - Duplicate Destination URLs within a worksheet -- flagged BEFORE any
        dedup step a downstream migration tool might apply, since a naive
        "keep one, drop the rest" dedup will otherwise silently lose a
        source site with no record it happened
      - The same Source appearing in two different worksheets mapped to
        DIFFERENT Destinations -- a real, confirmed failure mode where two
        supposedly-authoritative tabs quietly disagree
      - The same Destination appearing across two different worksheets
        unexpectedly

    OPTIONAL LIVE CONNECTIVITY (-TestConnectivity)
      - DNS resolution for every UNIQUE host found across all Source and
        Destination URLs (tested once per host, not once per row, to stay
        fast even at thousands of rows), flagging any row whose host failed
        to resolve. Off by default since it requires network access to
        every referenced host and adds real wall-clock time.

    Everything is written to a single formatted .xlsx report: a Summary
    sheet (counts by worksheet/issue-type/severity) and a Flagged Rows
    sheet (worksheet name, row number, title, issue type, severity,
    details, source, destination) with autofilter and frozen headers, so
    findings can be triaged, assigned, and tracked directly.

.PARAMETER ExcelPath
    Path to the workbook to audit.

.PARAMETER WorksheetNames
    Optional list of specific worksheet names to audit. If omitted, EVERY
    worksheet in the workbook is scanned, and any worksheet where both a
    Source and a Destination column can be auto-detected is audited;
    worksheets where they can't (e.g. a summary or dashboard tab) are
    skipped automatically and listed as skipped in the report's Summary
    sheet. If you name a worksheet explicitly and it has no detectable
    Source/Destination columns, that's reported as an error for that sheet
    rather than silently skipped, since you asked for it specifically.

.PARAMETER SourceColumnNames
    Candidate header names (case-insensitive, trimmed) checked to find the
    Source URL column on each worksheet. First match wins. Extend this list
    for a project that uses different terminology.

.PARAMETER DestinationColumnNames
    Candidate header names for the Destination URL column. Same matching
    rules as -SourceColumnNames.

.PARAMETER TitleColumnNames
    Candidate header names for a human-readable title/name column. Optional
    for the audit to run, but strongly recommended -- findings are far
    easier to triage with a title than with only a row number and a URL.

.PARAMETER SourceDomainAllowList
    Optional list of expected Source URL domain suffixes (e.g.
    'contoso.com', 'fabrikam.local'). If supplied, any Source URL whose
    host doesn't end with one of these is flagged -- catches a row
    pointed at an unexpected environment. If omitted, this check is
    skipped (no assumption is made about what domain is "correct").

.PARAMETER DestinationDomainAllowList
    Same as -SourceDomainAllowList, for the Destination URL's domain.

.PARAMETER DestinationManagedPaths
    Expected first-path-segment values for Destination URLs, e.g. 'sites',
    'teams'. Default covers standard SharePoint Online managed paths. A
    Destination whose first segment isn't in this list is flagged --
    catches typos like "/siets/" for "/sites/". Pass an empty array to
    disable this check for non-SharePoint destinations.

.PARAMETER ReservedManagedPathSegments
    Site-name segments that are reserved/invalid on most SharePoint
    deployments and cannot legally be used as an actual site name. A
    Destination URL whose LAST path segment exactly matches one of these
    is flagged.

.PARAMETER MaxTitleLength
    Titles longer than this are flagged (default 255, SharePoint's
    practical site-title ceiling). Set higher/lower for a different
    platform's limit, or 0 to disable.

.PARAMETER MaxUrlLength
    URLs longer than this are flagged (default 400, a safe SharePoint
    Online site-URL ceiling with headroom). Set 0 to disable.

.PARAMETER WorksheetMaxRows
    Caps every worksheet read at this many data rows (via Import-Excel's
    -EndRow), regardless of what the sheet's internal "used range" claims.
    This protects against a confirmed real failure mode (a sheet whose used
    range reached row 1,048,470 with about 18 rows of real data), not a
    hypothetical one. Default 20000.

.PARAMETER TestConnectivity
    Also DNS-resolve every unique host found across all Source/Destination
    URLs (once per host) and flag rows whose relevant host didn't resolve.
    Off by default -- requires network reachability to every referenced
    host and adds real time proportional to the number of unique hosts,
    not the number of rows.

.PARAMETER ConnectivityTimeoutSeconds
    Per-host DNS resolution timeout when -TestConnectivity is used (1-60).
    A host that does not answer in time is flagged as unreachable. Default 5.

.PARAMETER OutputPath
    Where to write the .xlsx report. Defaults to
    "<input file's folder>\<input file name>_AuditReport_<timestamp>.xlsx".

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    # Audit every worksheet in the workbook using default column detection
    .\Invoke-PTCCMappingAudit.ps1 -ExcelPath 'C:\Migration\Plan.xlsx'

.EXAMPLE
    # Audit two specific tabs, with a known-good source/destination domain
    .\Invoke-PTCCMappingAudit.ps1 -ExcelPath 'C:\Migration\Plan.xlsx' `
        -WorksheetNames 'Site Mapping','Subsite Mapping' `
        -SourceDomainAllowList 'contoso.local' `
        -DestinationDomainAllowList 'contoso.sharepoint.com'

.EXAMPLE
    # Include live DNS reachability checking
    .\Invoke-PTCCMappingAudit.ps1 -ExcelPath 'C:\Migration\Plan.xlsx' -TestConnectivity

.EXAMPLE
    # A mapping file that uses different column header conventions
    .\Invoke-PTCCMappingAudit.ps1 -ExcelPath 'C:\Migration\UserMap.xlsx' `
        -SourceColumnNames 'Legacy Mailbox','Old SMTP' `
        -DestinationColumnNames 'Target Mailbox','New SMTP' `
        -DestinationManagedPaths @()

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 or PowerShell 7 (ImportExcel; installed for the current user if
                  missing)

    Read-only against the input workbook. Writes only the report file (an existing file at
    -OutputPath is replaced).

    Changelog
    2.0.0 (2026-12-09) Renamed from Invoke-MigrationMappingAudit.ps1 (ProteconCorp, LLC naming); the
                       client-specific version-history block was removed from the help (client
                       name and counts). Bug fixes: a row with exactly one URL problem stopped the
                       audit under strict mode ("property 'Count' cannot be found": the one-item
                       issue list came back as a plain string), so a workbook with such a row never
                       got a report. A column header with stray spaces was found by the column
                       detection but then read back with the untrimmed name, so every value in it
                       came back blank (all rows flagged "Blank Source" and the Source checks never
                       ran); values are now read by the trimmed name. -ConnectivityTimeoutSeconds
                       was documented but
                       never used (Resolve-DnsName had no timeout); DNS checks now use .NET with a
                       per-host timeout, which also works outside Windows. The cross-worksheet
                       check called .TrimEnd() on a blank Destination and stopped the audit under
                       strict mode. -WhatIf failed before reporting because the default report path
                       was built with Resolve-Path (returns nothing under -WhatIf); paths are now
                       resolved without it. Finding-count rows no longer split worksheet names that
                       contain ", ". -Version/-v, Write-PTCCLog (Write-Information/Write-Warning)
                       instead of Write-Host, labelled attribution block. Checks unchanged.
    1.0.0              Initial release: generalized audit of source/destination mapping workbooks
                       (URL format, managed paths, reserved names, duplicates, cross-tab conflicts,
                       used-range bloat, optional DNS check).
#>

[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ExcelPath,

    [string[]]$WorksheetNames,

    [string[]]$SourceColumnNames = @(
        'Source URL', 'Source Site URL', 'Source Site Collection URL',
        'Source Sub-Sites URL', 'Source', 'Old URL', 'Legacy URL',
        'Source Sites', ' Source Sites', 'Legacy Site', 'From URL'
    ),

    [string[]]$DestinationColumnNames = @(
        'Destination URL', 'Destination Site URL', 'Destination Site Collection URL',
        'Destination', 'New URL', 'Target URL', 'Destination Sites',
        'Destination Site', 'To URL'
    ),

    [string[]]$TitleColumnNames = @(
        'Title', 'Name', 'Site Name', 'Display Name'
    ),

    [string[]]$SourceDomainAllowList = @(),

    [string[]]$DestinationDomainAllowList = @(),

    [string[]]$DestinationManagedPaths = @('sites', 'teams'),

    [string[]]$ReservedManagedPathSegments = @(
        'forms', '_layouts', '_vti_bin', '_catalogs', 'appdata',
        'app_browser', '_api', 'sitepages', '_private', 'personal'
    ),

    [int]$MaxTitleLength = 255,

    [int]$MaxUrlLength = 400,

    [int]$WorksheetMaxRows = 20000,

    [switch]$TestConnectivity,

    [ValidateRange(1, 60)]
    [int]$ConnectivityTimeoutSeconds = 5,

    [string]$OutputPath,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

begin {
    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Stop'

    if (-not $PSBoundParameters.ContainsKey('InformationAction')) { $InformationPreference = 'Continue' }

    $script:ScriptName = 'Invoke-PTCCMappingAudit'
    $script:ScriptVersion = '2.0.0'
    if ($Version) {
        Write-Output "$($script:ScriptName) $($script:ScriptVersion)"
        exit 0
    }

    function Write-PTCCLog {
        param(
            [Parameter(Mandatory)][ValidateSet('INFO', 'WARN', 'ERROR', 'SUCCESS')][string]$Level,
            [Parameter(Mandatory)][AllowEmptyString()][string]$Message
        )
        $line = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] [$Level] $Message"
        if ($Level -eq 'WARN') { Write-Warning -Message $line } else { Write-Information -MessageData $line }
    }

    function Test-PTCCHostResolution {
        # DNS lookup with a timeout; works in Windows PowerShell 5.1 and PowerShell 7 on any OS.
        param([Parameter(Mandatory)][string]$HostName, [Parameter(Mandatory)][int]$TimeoutSeconds)
        try {
            $lookup = [System.Net.Dns]::GetHostAddressesAsync($HostName)
            if (-not $lookup.Wait([TimeSpan]::FromSeconds($TimeoutSeconds))) { return $false }
            return (@($lookup.Result).Count -gt 0)
        }
        catch {
            return $false
        }
    }

    $ExcelPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExcelPath)

    Write-PTCCLog -Level 'INFO' -Message "Starting $($script:ScriptName) v$($script:ScriptVersion)"

    if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
        Write-PTCCLog -Level 'INFO' -Message "Module 'ImportExcel' not found -- installing to CurrentUser scope."
        if ($PSCmdlet.ShouldProcess('ImportExcel module', 'Install to CurrentUser')) {
            try {
                if (-not (Get-PackageProvider -Name NuGet -ErrorAction SilentlyContinue | Where-Object { $_.Version -ge [version]'2.8.5.201' })) {
                    Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force -ErrorAction Stop | Out-Null
                }
                Install-Module -Name ImportExcel -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
            }
            catch {
                throw "Failed to install required module 'ImportExcel': $($_.Exception.Message)"
            }
        }
    }
    Import-Module -Name ImportExcel -ErrorAction Stop

    function Get-CellValue {
        # Trimmed, case-insensitive header lookup -- a mapping file's header
        # cells often have stray leading/trailing whitespace (Import-Excel
        # uses header text verbatim as property names), so exact-name
        # lookups silently return $null without this.
        param([Parameter(Mandatory)]$Row, [Parameter(Mandatory)][string]$ColumnName)
        $wanted = $ColumnName.Trim()
        $prop = $Row.PSObject.Properties | Where-Object { $_.Name.Trim() -eq $wanted } | Select-Object -First 1
        if ($prop) { return $prop.Value }
        return $null
    }

    function Find-ColumnName {
        # Returns the FIRST actual header name on $Row matching any of
        # $Candidates (case-insensitive, trimmed), or $null if none match.
        param([Parameter(Mandatory)]$Row, [Parameter(Mandatory)][string[]]$Candidates)
        foreach ($candidate in $Candidates) {
            $prop = $Row.PSObject.Properties | Where-Object { $_.Name.Trim().ToLowerInvariant() -eq $candidate.Trim().ToLowerInvariant() } | Select-Object -First 1
            if ($prop) { return $prop.Name }
        }
        return $null
    }

    function Format-CellText {
        param([string]$Value)
        if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
        # Strip regular whitespace AND non-breaking spaces (a common hidden
        # artifact in pasted-from-web/Excel cells).
        return ($Value -replace [char]0x00A0, '').Trim()
    }

    function Test-MappingUrl {
        <#
            Comprehensive URL validity check for one Source or Destination
            value. Returns an array of issue strings (empty = clean).
        #>
        param(
            [string]$Url,
            [string[]]$AllowedDomains,
            [string[]]$ExpectedManagedPaths,
            [string[]]$ReservedSegments,
            [int]$MaxLength
        )
        $issues = [System.Collections.Generic.List[string]]::new()

        if ([string]::IsNullOrWhiteSpace($Url)) {
            $issues.Add('blank')
            return $issues
        }
        if ($Url -match '\s') {
            $issues.Add('embedded whitespace (URL is not valid as written)')
        }
        if ($MaxLength -gt 0 -and $Url.Length -gt $MaxLength) {
            $issues.Add("exceeds $MaxLength characters ($($Url.Length))")
        }

        $uri = $null
        if (-not [Uri]::TryCreate($Url, [UriKind]::Absolute, [ref]$uri)) {
            $issues.Add('not a valid absolute URI')
            return $issues
        }
        if ($uri.Scheme -notin @('http', 'https')) {
            $issues.Add("unexpected scheme '$($uri.Scheme)' (expected http/https)")
        }
        if ([string]::IsNullOrWhiteSpace($uri.Host)) {
            $issues.Add('no host')
        }
        elseif ($AllowedDomains -and $AllowedDomains.Count -gt 0) {
            $hostMatch = $false
            foreach ($domain in $AllowedDomains) {
                if ($uri.Host.ToLowerInvariant().EndsWith($domain.ToLowerInvariant())) { $hostMatch = $true; break }
            }
            if (-not $hostMatch) {
                $issues.Add("host '$($uri.Host)' is outside the allowed domain list")
            }
        }

        $pathSegments = @($uri.AbsolutePath.Trim('/') -split '/' | Where-Object { $_ })
        if ($pathSegments.Count -gt 0) {
            if ($ExpectedManagedPaths -and $ExpectedManagedPaths.Count -gt 0) {
                $firstSeg = $pathSegments[0].ToLowerInvariant()
                if ($firstSeg -notin ($ExpectedManagedPaths | ForEach-Object { $_.ToLowerInvariant() })) {
                    $issues.Add("managed path '/$($pathSegments[0])/' is not in the expected set ($($ExpectedManagedPaths -join ', '))")
                }
            }
            $lastSeg = $pathSegments[$pathSegments.Count - 1]
            if ($ReservedSegments -and ($lastSeg.ToLowerInvariant() -in ($ReservedSegments | ForEach-Object { $_.ToLowerInvariant() }))) {
                $issues.Add("site-name segment '$lastSeg' matches a reserved/invalid name")
            }
            foreach ($seg in $pathSegments) {
                if ($seg -match '["#%&\*:<>\?\{\}\|~]') {
                    $issues.Add("path segment '$seg' contains a disallowed character")
                    break
                }
            }
        }

        return $issues
    }

    function Import-AuditWorksheet {
        param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][string]$WorksheetName)
        Write-PTCCLog -Level 'INFO' -Message "Reading worksheet '$WorksheetName' ..."
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        try {
            $rows = @(Import-Excel -Path $Path -WorksheetName $WorksheetName -EndRow $WorksheetMaxRows -ErrorAction Stop)
        }
        finally { $sw.Stop() }
        Write-PTCCLog -Level 'SUCCESS' -Message "  Read $($rows.Count) row(s) in $([Math]::Round($sw.Elapsed.TotalSeconds,1))s."
        if ($rows.Count -ge ($WorksheetMaxRows - 1)) {
            $lastBlank = $rows.Count -gt 0 -and -not ($rows[$rows.Count - 1].PSObject.Properties | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_.Value) } | Select-Object -First 1)
            if ($lastBlank) {
                Write-PTCCLog -Level 'WARN' -Message "  Hit -WorksheetMaxRows ($WorksheetMaxRows) but the last row is blank -- likely used-range bloat (Excel's internal 'used range' extending far past real data), not real truncation. Worth cleaning up in the source file, but not a data-loss risk here."
            }
            else {
                Write-PTCCLog -Level 'WARN' -Message "  Hit -WorksheetMaxRows ($WorksheetMaxRows) and the last row still has data -- this may be REAL truncation. Rerun with a higher -WorksheetMaxRows."
            }
        }
        return $rows
    }

    $allFindings = [System.Collections.Generic.List[object]]::new()
    $worksheetSummaries = [System.Collections.Generic.List[object]]::new()
    $allMappingRows = [System.Collections.Generic.List[object]]::new()   # for cross-tab checks
    $skippedWorksheets = [System.Collections.Generic.List[object]]::new()

    function Add-Finding {
        param($Worksheet, $Row, $Title, $IssueType, $Severity, $Details, $Source, $Destination)
        $allFindings.Add([PSCustomObject]@{
            Worksheet   = $Worksheet
            Row         = $Row
            Title       = $Title
            IssueType   = $IssueType
            Severity    = $Severity
            Details     = $Details
            Source      = $Source
            Destination = $Destination
        })
    }
}

process {
    $wb = $null
    try {
        $wb = Open-ExcelPackage -Path $ExcelPath -ErrorAction Stop
        $allSheetNames = $wb.Workbook.Worksheets | ForEach-Object { $_.Name }
    }
    finally {
        if ($wb) { Close-ExcelPackage -ExcelPackage $wb -NoSave -ErrorAction SilentlyContinue }
    }

    $targetSheets = if ($WorksheetNames -and $WorksheetNames.Count -gt 0) { $WorksheetNames } else { $allSheetNames }
    $explicitlyRequested = [bool]($WorksheetNames -and $WorksheetNames.Count -gt 0)

    foreach ($sheetName in $targetSheets) {
        if ($sheetName -notin $allSheetNames) {
            Write-PTCCLog -Level 'ERROR' -Message "Worksheet '$sheetName' not found in the workbook -- skipping."
            $skippedWorksheets.Add([PSCustomObject]@{ Worksheet = $sheetName; Reason = 'Worksheet not found in workbook' })
            continue
        }

        $rows = Import-AuditWorksheet -Path $ExcelPath -WorksheetName $sheetName
        if ($rows.Count -eq 0) {
            $skippedWorksheets.Add([PSCustomObject]@{ Worksheet = $sheetName; Reason = 'No data rows' })
            continue
        }

        $srcCol = Find-ColumnName -Row $rows[0] -Candidates $SourceColumnNames
        $dstCol = Find-ColumnName -Row $rows[0] -Candidates $DestinationColumnNames
        $titleCol = Find-ColumnName -Row $rows[0] -Candidates $TitleColumnNames

        if (-not $srcCol -or -not $dstCol) {
            $reason = "Could not detect both a Source and a Destination column (Source match: $(if ($srcCol) { $srcCol } else { 'none' }); Destination match: $(if ($dstCol) { $dstCol } else { 'none' }))"
            if ($explicitlyRequested) {
                Write-PTCCLog -Level 'ERROR' -Message "Worksheet '$sheetName': $reason"
            }
            else {
                Write-PTCCLog -Level 'INFO' -Message "Worksheet '$sheetName': not a mapping tab, skipping ($reason)."
            }
            $skippedWorksheets.Add([PSCustomObject]@{ Worksheet = $sheetName; Reason = $reason })
            continue
        }

        Write-PTCCLog -Level 'SUCCESS' -Message "Worksheet '$sheetName': auditing as a mapping tab (Source='$srcCol', Destination='$dstCol', Title='$(if ($titleCol) { $titleCol } else { '(none detected)' })')."

        $sheetRows = [System.Collections.Generic.List[object]]::new()
        $rowNum = 1
        foreach ($r in $rows) {
            $rowNum++
            $title = if ($titleCol) { Format-CellText (Get-CellValue $r $titleCol) } else { $null }
            $src = Format-CellText (Get-CellValue $r $srcCol)
            $dst = Format-CellText (Get-CellValue $r $dstCol)
            if (-not $title -and -not $src -and -not $dst) { continue }
            $entry = [PSCustomObject]@{ Worksheet = $sheetName; Row = $rowNum; Title = $title; Source = $src; Destination = $dst }
            $sheetRows.Add($entry)
            $allMappingRows.Add($entry)
        }

        # --- Blank fields ---
        foreach ($r in $sheetRows) {
            if (-not $r.Source) {
                Add-Finding -Worksheet $sheetName -Row $r.Row -Title $r.Title -IssueType 'Blank Source' -Severity 'Critical' -Details 'Source URL is blank' -Source $r.Source -Destination $r.Destination
            }
            if (-not $r.Destination) {
                Add-Finding -Worksheet $sheetName -Row $r.Row -Title $r.Title -IssueType 'Blank Destination' -Severity 'Critical' -Details 'Destination URL is blank' -Source $r.Source -Destination $r.Destination
            }
        }

        # --- Self-mapping (Source == Destination) ---
        foreach ($r in $sheetRows) {
            if ($r.Source -and $r.Destination -and ($r.Source.TrimEnd('/').ToLowerInvariant() -eq $r.Destination.TrimEnd('/').ToLowerInvariant())) {
                Add-Finding -Worksheet $sheetName -Row $r.Row -Title $r.Title -IssueType 'Source equals Destination' -Severity 'Medium' -Details 'Source and Destination are identical -- likely a copy-paste error' -Source $r.Source -Destination $r.Destination
            }
        }

        # --- URL format ---
        foreach ($r in $sheetRows) {
            if ($r.Source) {
                $issues = @(Test-MappingUrl -Url $r.Source -AllowedDomains $SourceDomainAllowList -ExpectedManagedPaths @() -ReservedSegments @() -MaxLength $MaxUrlLength)
                if ($issues.Count -gt 0) {
                    Add-Finding -Worksheet $sheetName -Row $r.Row -Title $r.Title -IssueType 'Source URL format' -Severity 'Critical' -Details ($issues -join '; ') -Source $r.Source -Destination $r.Destination
                }
            }
            if ($r.Destination) {
                $issues = @(Test-MappingUrl -Url $r.Destination -AllowedDomains $DestinationDomainAllowList -ExpectedManagedPaths $DestinationManagedPaths -ReservedSegments $ReservedManagedPathSegments -MaxLength $MaxUrlLength)
                if ($issues.Count -gt 0) {
                    Add-Finding -Worksheet $sheetName -Row $r.Row -Title $r.Title -IssueType 'Destination URL format' -Severity 'Critical' -Details ($issues -join '; ') -Source $r.Source -Destination $r.Destination
                }
            }
        }

        # --- Title length ---
        if ($MaxTitleLength -gt 0) {
            foreach ($r in $sheetRows) {
                if ($r.Title -and $r.Title.Length -gt $MaxTitleLength) {
                    Add-Finding -Worksheet $sheetName -Row $r.Row -Title $r.Title -IssueType 'Title too long' -Severity 'Low' -Details "Title is $($r.Title.Length) characters (limit $MaxTitleLength)" -Source $r.Source -Destination $r.Destination
                }
            }
        }

        # --- Exact duplicate rows ---
        $exactDupeGroups = $sheetRows | Where-Object { $_.Source -and $_.Destination } | Group-Object { "$($_.Title)|$($_.Source.ToLowerInvariant())|$($_.Destination.ToLowerInvariant())" } | Where-Object { $_.Count -gt 1 }
        foreach ($g in $exactDupeGroups) {
            foreach ($r in $g.Group) {
                $others = @($g.Group | Where-Object { $_.Row -ne $r.Row } | ForEach-Object { $_.Row })
                Add-Finding -Worksheet $sheetName -Row $r.Row -Title $r.Title -IssueType 'Exact duplicate row' -Severity 'Medium' -Details ('Identical Title+Source+Destination also at row(s): ' + ($others -join ', ')) -Source $r.Source -Destination $r.Destination
            }
        }

        # --- Duplicate Source within this worksheet ---
        $srcGroups = $sheetRows | Where-Object { $_.Source } | Group-Object { $_.Source.TrimEnd('/').ToLowerInvariant() } | Where-Object { $_.Count -gt 1 }
        foreach ($g in $srcGroups) {
            foreach ($r in $g.Group) {
                $others = @($g.Group | Where-Object { $_.Row -ne $r.Row } | ForEach-Object { $_.Row })
                Add-Finding -Worksheet $sheetName -Row $r.Row -Title $r.Title -IssueType 'Duplicate Source URL' -Severity 'High' -Details ('Same Source also used by row(s): ' + ($others -join ', ')) -Source $r.Source -Destination $r.Destination
            }
        }

        # --- Duplicate Destination within this worksheet ---
        $dstGroups = $sheetRows | Where-Object { $_.Destination } | Group-Object { $_.Destination.TrimEnd('/').ToLowerInvariant() } | Where-Object { $_.Count -gt 1 }
        foreach ($g in $dstGroups) {
            foreach ($r in $g.Group) {
                $others = @($g.Group | Where-Object { $_.Row -ne $r.Row } | ForEach-Object { $_.Row })
                Add-Finding -Worksheet $sheetName -Row $r.Row -Title $r.Title -IssueType 'Duplicate Destination URL' -Severity 'High' -Details ('Same Destination also used by row(s): ' + ($others -join ', ') + ' -- a naive dedup-by-destination step would silently drop all but one of these') -Source $r.Source -Destination $r.Destination
            }
        }

        $worksheetSummaries.Add([PSCustomObject]@{ Worksheet = $sheetName; RowsAudited = $sheetRows.Count; SourceColumn = $srcCol; DestinationColumn = $dstCol; TitleColumn = $(if ($titleCol) { $titleCol } else { '(none)' }) })
    }

    # --- Cross-worksheet checks ---
    if ($worksheetSummaries.Count -gt 1) {
        Write-PTCCLog -Level 'INFO' -Message "Running cross-worksheet consistency checks across $($worksheetSummaries.Count) audited worksheet(s)..."

        $bySource = $allMappingRows | Where-Object { $_.Source } | Group-Object { $_.Source.TrimEnd('/').ToLowerInvariant() }
        foreach ($g in $bySource) {
            $distinctDests = @($g.Group | Where-Object { $_.Destination } | ForEach-Object { $_.Destination.TrimEnd('/').ToLowerInvariant() } | Select-Object -Unique)
            $distinctSheets = @($g.Group | ForEach-Object { $_.Worksheet } | Select-Object -Unique)
            if ($distinctDests.Count -gt 1 -and $distinctSheets.Count -gt 1) {
                foreach ($r in $g.Group) {
                    $rDest = ([string]$r.Destination).TrimEnd('/').ToLowerInvariant()
                    $conflicting = @($g.Group | Where-Object { $_.Worksheet -ne $r.Worksheet -and $_.Destination -and $rDest -and ([string]$_.Destination).TrimEnd('/').ToLowerInvariant() -ne $rDest })
                    if ($conflicting.Count -gt 0) {
                        $detailList = ($conflicting | ForEach-Object { "$($_.Worksheet) Row $($_.Row): $($_.Destination)" }) -join ' | '
                        Add-Finding -Worksheet $r.Worksheet -Row $r.Row -Title $r.Title -IssueType 'Cross-tab destination conflict' -Severity 'Critical' -Details "Same Source, but a different Destination elsewhere: $detailList" -Source $r.Source -Destination $r.Destination
                    }
                }
            }
        }

        $byDest = $allMappingRows | Where-Object { $_.Destination } | Group-Object { $_.Destination.TrimEnd('/').ToLowerInvariant() }
        foreach ($g in $byDest) {
            $distinctSheets = @($g.Group | ForEach-Object { $_.Worksheet } | Select-Object -Unique)
            if ($distinctSheets.Count -gt 1) {
                foreach ($r in $g.Group) {
                    $others = @($g.Group | Where-Object { -not ($_.Worksheet -eq $r.Worksheet -and $_.Row -eq $r.Row) } | ForEach-Object { "$($_.Worksheet) Row $($_.Row)" })
                    Add-Finding -Worksheet $r.Worksheet -Row $r.Row -Title $r.Title -IssueType 'Cross-tab destination collision' -Severity 'Low' -Details ('Same Destination also appears in: ' + ($others -join ', ')) -Source $r.Source -Destination $r.Destination
                }
            }
        }
    }

    # --- Optional connectivity check ---
    if ($TestConnectivity) {
        Write-PTCCLog -Level 'INFO' -Message "Resolving unique hosts (-TestConnectivity)..."
        $allHosts = [System.Collections.Generic.HashSet[string]]::new()
        foreach ($r in $allMappingRows) {
            foreach ($u in @($r.Source, $r.Destination)) {
                if ($u) {
                    $uri = $null
                    if ([Uri]::TryCreate($u, [UriKind]::Absolute, [ref]$uri) -and $uri.Host) {
                        [void]$allHosts.Add($uri.Host.ToLowerInvariant())
                    }
                }
            }
        }
        Write-PTCCLog -Level 'INFO' -Message "  $($allHosts.Count) unique host(s) to check."
        $hostResults = @{}
        foreach ($h in $allHosts) {
            $hostResults[$h] = Test-PTCCHostResolution -HostName $h -TimeoutSeconds $ConnectivityTimeoutSeconds
            if (-not $hostResults[$h]) {
                Write-PTCCLog -Level 'WARN' -Message "  DNS resolution failed or timed out ($ConnectivityTimeoutSeconds s): $h"
            }
        }
        foreach ($r in $allMappingRows) {
            foreach ($pair in @(@{Field='Source'; Url=$r.Source}, @{Field='Destination'; Url=$r.Destination})) {
                if (-not $pair.Url) { continue }
                $uri = $null
                if ([Uri]::TryCreate($pair.Url, [UriKind]::Absolute, [ref]$uri) -and $uri.Host) {
                    $h = $uri.Host.ToLowerInvariant()
                    if ($hostResults.ContainsKey($h) -and -not $hostResults[$h]) {
                        Add-Finding -Worksheet $r.Worksheet -Row $r.Row -Title $r.Title -IssueType "$($pair.Field) host unreachable" -Severity 'High' -Details "DNS resolution failed or timed out for '$h'" -Source $r.Source -Destination $r.Destination
                    }
                }
            }
        }
    }
}

end {
    if (-not $OutputPath) {
        $inputFolder = Split-Path -Path $ExcelPath -Parent
        $inputName = [System.IO.Path]::GetFileNameWithoutExtension($ExcelPath)
        $OutputPath = Join-Path -Path $inputFolder -ChildPath "$($inputName)_AuditReport_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx"
    }
    $OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)

    $sevOrder = @{ 'Critical' = 0; 'High' = 1; 'Medium' = 2; 'Low' = 3 }
    $sorted = @($allFindings | Sort-Object -Property @{Expression = { $_.Worksheet } }, @{Expression = { $sevOrder[$_.Severity] } }, Row)

    Write-PTCCLog -Level 'INFO' -Message "`n--- Summary ---"
    Write-PTCCLog -Level 'INFO' -Message "Worksheets audited : $($worksheetSummaries.Count)"
    foreach ($ws in $worksheetSummaries) {
        Write-PTCCLog -Level 'INFO' -Message "  $($ws.Worksheet): $($ws.RowsAudited) rows (Source='$($ws.SourceColumn)', Destination='$($ws.DestinationColumn)')"
    }
    if ($skippedWorksheets.Count -gt 0) {
        Write-PTCCLog -Level 'INFO' -Message "Worksheets skipped : $($skippedWorksheets.Count)"
        foreach ($sk in $skippedWorksheets) { Write-PTCCLog -Level 'INFO' -Message "  $($sk.Worksheet): $($sk.Reason)" }
    }
    Write-PTCCLog -Level 'INFO' -Message "Total findings      : $($allFindings.Count)"
    $allFindings | Group-Object Severity | Sort-Object { $sevOrder[$_.Name] } | ForEach-Object {
        Write-PTCCLog -Level 'INFO' -Message "  $($_.Name): $($_.Count)"
    }

    if ($PSCmdlet.ShouldProcess($OutputPath, 'Write audit report')) {
        Remove-Item -LiteralPath $OutputPath -ErrorAction SilentlyContinue

        # Summary sheet
        $summaryRows = [System.Collections.Generic.List[object]]::new()
        $summaryRows.Add([PSCustomObject]@{ Section = 'Input file'; Detail = $ExcelPath })
        $summaryRows.Add([PSCustomObject]@{ Section = 'Generated'; Detail = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') })
        $summaryRows.Add([PSCustomObject]@{ Section = ''; Detail = '' })
        foreach ($ws in $worksheetSummaries) {
            $summaryRows.Add([PSCustomObject]@{ Section = "Worksheet: $($ws.Worksheet)"; Detail = "$($ws.RowsAudited) rows | Source='$($ws.SourceColumn)' Destination='$($ws.DestinationColumn)' Title='$($ws.TitleColumn)'" })
        }
        foreach ($sk in $skippedWorksheets) {
            $summaryRows.Add([PSCustomObject]@{ Section = "Skipped: $($sk.Worksheet)"; Detail = $sk.Reason })
        }
        $summaryRows | Export-Excel -Path $OutputPath -WorksheetName 'Summary' -AutoSize -BoldTopRow -FreezeTopRow

        $countsByIssue = @($allFindings | Group-Object -Property Worksheet, IssueType, Severity | ForEach-Object {
                $first = $_.Group[0]
                [PSCustomObject]@{ Worksheet = $first.Worksheet; IssueType = $first.IssueType; Severity = $first.Severity; Count = $_.Count }
            } | Sort-Object -Property Worksheet, @{Expression = { $sevOrder[$_.Severity] } })
        # Deliberately a separate worksheet rather than a second Export-Excel
        # call targeting the same 'Summary' sheet at a later -StartRow --
        # ImportExcel's cross-call append behavior onto an existing sheet
        # wasn't something verifiable without a live PowerShell/ImportExcel
        # session, so this avoids relying on it.
        if ($countsByIssue.Count -gt 0) {
            $countsByIssue | Export-Excel -Path $OutputPath -WorksheetName 'Finding Counts' -AutoSize -BoldTopRow -FreezeTopRow -AutoFilter -TableName 'FindingCounts'
        }

        # Flagged Rows sheet with conditional formatting by severity
        $condFormats = @(
            New-ConditionalText -Text 'Critical' -ConditionalTextColor DarkRed -BackgroundColor LightPink -Range 'E:E'
            New-ConditionalText -Text 'High' -ConditionalTextColor DarkOrange -BackgroundColor Bisque -Range 'E:E'
            New-ConditionalText -Text 'Medium' -ConditionalTextColor Chocolate -BackgroundColor LightYellow -Range 'E:E'
            New-ConditionalText -Text 'Low' -ConditionalTextColor Gray -Range 'E:E'
        )
        if ($sorted.Count -gt 0) {
            $sorted | Export-Excel -Path $OutputPath -WorksheetName 'Flagged Rows' -AutoSize -BoldTopRow -FreezeTopRow -AutoFilter -ConditionalText $condFormats
        }
        else {
            [PSCustomObject]@{ Result = 'No findings -- mapping data passed all checks.' } | Export-Excel -Path $OutputPath -WorksheetName 'Flagged Rows' -AutoSize -BoldTopRow
        }

        Write-PTCCLog -Level 'SUCCESS' -Message "Report written to: $OutputPath"
    }

    Write-PTCCLog -Level 'INFO' -Message "Completed $($script:ScriptName) v$($script:ScriptVersion)"
}
# End of Script
