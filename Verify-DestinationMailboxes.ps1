#Requires -Version 5.1
<#
.SYNOPSIS
    Verifies destination mailboxes for In Progress and Not Started migrations
    against the live destination tenant.

.DESCRIPTION
    Reads the ShareGate-Copying_and_Not_Started.xlsx override file (same one
    used by the Python analysis scripts) and for every mailbox in the
    "In-Progress" and "Not Started" tabs, checks the live destination tenant to
    confirm whether:

        FOUND     - Destination mailbox exists exactly as listed
        CHANGED   - A mailbox with the same local-part exists but at a different
                    domain / alias (possible post-migration rename)
        NOT FOUND - No mailbox found at the destination matching the address
                    or the local-part

    Writes three output files to -OutputFolder:
        DestinationVerification_<timestamp>.csv   - Full results, all rows
        DestinationVerification_<timestamp>.xlsx  - Colour-coded Excel report
        DestinationVerification_<timestamp>.txt   - Plain-text log

    The report is designed to be reviewed before queuing the next batch so
    you can fix or skip any mailboxes whose destination address has changed.

.PARAMETER OverridesFile
    Path to ShareGate-Copying_and_Not_Started.xlsx.
    Must contain an "In-Progress" tab and/or a "Not Started" tab.

.PARAMETER DestCredential
    Credentials for the destination tenant admin account.
    If omitted, an interactive browser sign-in prompt is shown.

.PARAMETER OutputFolder
    Where output files are written. Created automatically if missing.
    Default: .\DestVerification_<yyyyMMdd_HHmmss>

.PARAMETER IncludeInProgress
    Include mailboxes from the "In-Progress" tab. Default: $true

.PARAMETER IncludeNotStarted
    Include mailboxes from the "Not Started" tab. Default: $true

.EXAMPLE
    # Interactive sign-in, check both tabs
    .\Verify-DestinationMailboxes.ps1 `
        -OverridesFile "C:\Migration\ShareGate-Copying_and_Not_Started.xlsx"

.EXAMPLE
    # Pre-supplied credentials, check Not Started only
    $cred = Get-Credential
    .\Verify-DestinationMailboxes.ps1 `
        -OverridesFile     "C:\Migration\ShareGate-Copying_and_Not_Started.xlsx" `
        -DestCredential    $cred `
        -IncludeInProgress $false

.NOTES
    REQUIREMENTS
    - Windows PowerShell 5.1
    - Run from inside Sharegate Migrate, or after: Import-Module Sharegate
    - ImportExcel module (auto-installed if missing):
        Install-Module -Name ImportExcel -Scope CurrentUser
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path $_ -PathType Leaf })]
    [string]$OverridesFile,

    [System.Management.Automation.PSCredential]$DestCredential = $null,

    [string]$OutputFolder = "",

    [bool]$IncludeInProgress = $true,
    [bool]$IncludeNotStarted = $true
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# =============================================================================
# SECTION 1  -  Prerequisites
# =============================================================================

if (-not (Get-Command 'sharegate\Get-Mailbox' -ErrorAction SilentlyContinue) -and
    -not (Get-Command 'Get-Mailbox'            -ErrorAction SilentlyContinue)) {
    throw @"

Sharegate PowerShell module is not loaded.

To fix:
  1. Open PowerShell from inside the Sharegate Migrate application.
  2. Or run: Import-Module Sharegate

"@
}

if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Host "ImportExcel not found - installing to CurrentUser scope..." -ForegroundColor Yellow
    Install-Module -Name ImportExcel -Scope CurrentUser -Force -AllowClobber
}
Import-Module ImportExcel -ErrorAction Stop

# =============================================================================
# SECTION 2  -  Paths and logging
# =============================================================================

$timestamp    = Get-Date -Format 'yyyyMMdd_HHmmss'
if (-not $OutputFolder) {
    $OutputFolder = Join-Path $PSScriptRoot "DestVerification_$timestamp"
}
if (-not (Test-Path $OutputFolder)) {
    New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
}

$outCsv  = Join-Path $OutputFolder "DestinationVerification_$timestamp.csv"
$outXlsx = Join-Path $OutputFolder "DestinationVerification_$timestamp.xlsx"
$logFile = Join-Path $OutputFolder "DestinationVerification_$timestamp.txt"

function Write-Log {
    param([string]$Message, [string]$Level = 'INFO')
    $ts   = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $line = "[$ts] [$($Level.PadRight(5))] $Message"
    $line | Add-Content -Path $logFile -Encoding UTF8
    $fg   = switch ($Level) {
        'OK'    { 'Green'  }
        'WARN'  { 'Yellow' }
        'ERROR' { 'Red'    }
        'HEAD'  { 'White'  }
        default { 'Cyan'   }
    }
    Write-Host $line -ForegroundColor $fg
}

Write-Log "================================================================" 'HEAD'
Write-Log "  Destination Mailbox Verification" 'HEAD'
Write-Log "  Overrides file: $OverridesFile"
Write-Log "  Output folder:  $OutputFolder"
Write-Log "================================================================" 'HEAD'

# =============================================================================
# SECTION 3  -  Load override Excel
# =============================================================================

Write-Log "Loading override file..."

$allItems = [System.Collections.Generic.List[hashtable]]::new()

# Tab name aliases accepted
$ipAliases = @('In-Progress', 'In Progress', 'InProgress', 'Copying')
$nsAliases = @('Not Started', 'NotStarted', 'Not-Started')

$xl        = $null
try { $xl = Open-ExcelPackage -Path $OverridesFile } catch { throw "Cannot open Excel: $OverridesFile - $($_.Exception.Message)" }

foreach ($ws in $xl.Workbook.Worksheets) {
    $sheetName = $ws.Name
    $statusTag = $null
    if ($IncludeInProgress -and $ipAliases -contains $sheetName) { $statusTag = 'In Progress' }
    if ($IncludeNotStarted -and $nsAliases -contains $sheetName) { $statusTag = 'Not Started'  }
    if (-not $statusTag) { continue }

    Write-Log "  Reading sheet: '$sheetName' -> $statusTag"

    # Find header row and column indices
    $headers   = @{}
    $headerRow = 1
    for ($col = 1; $col -le $ws.Dimension.End.Column; $col++) {
        $val = $ws.Cells[$headerRow, $col].Text.Trim().ToLower()
        if ($val) { $headers[$val] = $col }
    }

    # Identify source and destination columns (flexible naming)
    $srcColIdx = $null; $dstColIdx = $null; $srvColIdx = $null
    foreach ($h in $headers.Keys) {
        if ($h -match 'source|srcsmtp|src email|source email') { $srcColIdx = $headers[$h] }
        if ($h -match 'dest|dstsmtp|dst email|destination')    { $dstColIdx = $headers[$h] }
        if ($h -match 'server')                                 { $srvColIdx = $headers[$h] }
    }
    if (-not $srcColIdx) { Write-Log "  No source column found in '$sheetName' - skipping" 'WARN'; continue }
    if (-not $dstColIdx) { Write-Log "  No destination column found in '$sheetName' - skipping" 'WARN'; continue }

    for ($row = $headerRow + 1; $row -le $ws.Dimension.End.Row; $row++) {
        $srcEmail = $ws.Cells[$row, $srcColIdx].Text.Trim()
        $dstEmail = $ws.Cells[$row, $dstColIdx].Text.Trim()
        $server   = if ($srvColIdx) { $ws.Cells[$row, $srvColIdx].Text.Trim() } else { '' }

        if (-not $srcEmail -or $srcEmail.ToLower() -eq 'nan') { continue }

        $allItems.Add(@{
            Status      = $statusTag
            Source      = $srcEmail
            Destination = $dstEmail
            Server      = $server
        })
    }
}

Close-ExcelPackage $xl -NoSave

$uniqueItems = $allItems | Sort-Object { $_['Destination'] } |
    Group-Object { "$($_['Source'])|$($_['Destination'])" } |
    ForEach-Object { $_.Group[0] }

Write-Log "  Total unique entries: $($uniqueItems.Count)  (In Progress + Not Started)"

if ($uniqueItems.Count -eq 0) {
    Write-Log "Nothing to verify - no matching entries found in the override file." 'WARN'
    return
}

# =============================================================================
# SECTION 4  -  Connect to destination tenant
# =============================================================================

Write-Log ""
Write-Log "Connecting to destination tenant..."
if ($DestCredential) {
    $dstConn = Connect-MicrosoftOnline -Credentials $DestCredential
} else {
    Write-Log "  No -DestCredential supplied - browser sign-in will open."
    $dstConn = Connect-MicrosoftOnline
}
Write-Log "  Connected." 'OK'

# =============================================================================
# SECTION 5  -  Verify each destination mailbox
# =============================================================================

Write-Log ""
Write-Log "Verifying $($uniqueItems.Count) destination mailbox(es)..."
Write-Log "----------------------------------------------------------------"

$results  = [System.Collections.Generic.List[PSObject]]::new()
$nFound   = 0
$nChanged = 0
$nMissing = 0

$idx = 0
foreach ($item in $uniqueItems) {
    $idx++
    $srcEmail = $item['Source']
    $dstEmail = $item['Destination']
    $status   = $item['Status']
    $server   = $item['Server']

    $localPart = ($dstEmail -split '@')[0]
    $result    = 'UNKNOWN'
    $actualEmail    = ''
    $actualDisplay  = ''
    $actualType     = ''
    $notes          = ''

    Write-Log "[$idx/$($uniqueItems.Count)] $dstEmail"

    # Try 1: exact email match
    try {
        $mbox = sharegate\Get-Mailbox -EmailAddress $dstEmail -Connection $dstConn -ErrorAction Stop
        if ($mbox) {
            $result       = 'FOUND'
            $actualEmail  = $mbox.EmailAddress
            $actualDisplay= $mbox.Name
            $actualType   = if ($mbox.PSObject.Properties['MailboxType']) { $mbox.MailboxType } else { 'Unknown' }
            $notes        = 'Exact match'
            $nFound++
            Write-Log "  FOUND  - $($mbox.EmailAddress)  ($actualType)" 'OK'
        }
    }
    catch {
        # Exact match failed - try searching by local-part in a different domain
        $result = 'NOT FOUND'
        $notes  = "Exact address not found at destination"

        # Try 2: search by display name / local-part to detect renamed/moved mailbox
        try {
            # Get-Mailbox may support a search/filter on some Sharegate versions
            $searchResult = sharegate\Get-Mailbox -EmailAddress "$localPart@*" `
                                -Connection $dstConn -ErrorAction SilentlyContinue
            if ($searchResult) {
                $result       = 'CHANGED'
                $actualEmail  = $searchResult.EmailAddress
                $actualDisplay= $searchResult.Name
                $actualType   = if ($searchResult.PSObject.Properties['MailboxType']) { $searchResult.MailboxType } else { 'Unknown' }
                $notes        = "Local-part '$localPart' found at different address: $($searchResult.EmailAddress)"
                $nChanged++
                Write-Log "  CHANGED - Was: $dstEmail  Now: $($searchResult.EmailAddress)" 'WARN'
            }
            else {
                $nMissing++
                Write-Log "  NOT FOUND - $dstEmail does not exist at destination" 'WARN'
            }
        }
        catch {
            $nMissing++
            Write-Log "  NOT FOUND - $dstEmail  ($($_.Exception.Message -replace '\r?\n',' '))" 'WARN'
        }
    }

    $results.Add([PSCustomObject]@{
        '#'                   = $idx
        'Migration Status'    = $status
        'Source Email'        = $srcEmail
        'Destination (Listed)'= $dstEmail
        'Verification Result' = $result
        'Actual Email Found'  = $actualEmail
        'Display Name'        = $actualDisplay
        'Mailbox Type'        = $actualType
        'Server'              = $server
        'Notes'               = $notes
    })
}

# =============================================================================
# SECTION 6  -  Write outputs
# =============================================================================

Write-Log ""
Write-Log "Writing output files..."

# CSV
$results | Export-Csv -Path $outCsv -NoTypeInformation -Encoding UTF8
Write-Log "  CSV:  $outCsv"

# Excel - colour-coded by result
$changedRows = @($results | Where-Object { $_.'Verification Result' -eq 'CHANGED'   })
$missingRows = @($results | Where-Object { $_.'Verification Result' -eq 'NOT FOUND' })

$xlBase = @{
    Path        = $outXlsx
    AutoSize    = $true
    TableStyle  = 'Medium2'
    FreezeTopRow= $true
}

# Summary tab
$summaryData = @(
    [PSCustomObject]@{ Metric = 'Verification run date';    Value = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') }
    [PSCustomObject]@{ Metric = 'Override file';            Value = $OverridesFile }
    [PSCustomObject]@{ Metric = 'Total mailboxes checked';  Value = $results.Count }
    [PSCustomObject]@{ Metric = 'FOUND (exact match)';      Value = $nFound }
    [PSCustomObject]@{ Metric = 'CHANGED (address differs)';Value = $nChanged }
    [PSCustomObject]@{ Metric = 'NOT FOUND (missing)';      Value = $nMissing }
)
$summaryData | Export-Excel @xlBase -WorksheetName 'Summary' `
    -Title "Destination Mailbox Verification"

# All results tab - conditional formatting by result column (col C = Verification Result)
$results | Export-Excel @xlBase -WorksheetName 'All Results' `
    -ConditionalText (
        New-ConditionalText 'FOUND'     -Range 'E:E' -BackgroundColor '#D1FAE5' -ForegroundColor '#065F46',
        New-ConditionalText 'CHANGED'   -Range 'E:E' -BackgroundColor '#FEF9C3' -ForegroundColor '#78350F',
        New-ConditionalText 'NOT FOUND' -Range 'E:E' -BackgroundColor '#FEE2E2' -ForegroundColor '#991B1B'
    )

# Individual tabs for CHANGED and NOT FOUND (the ones needing action)
if ($changedRows.Count -gt 0) {
    $changedRows | Export-Excel @xlBase -WorksheetName 'CHANGED - Needs Review' `
        -Title "These mailboxes exist at destination but at a different address"
}

if ($missingRows.Count -gt 0) {
    $missingRows | Export-Excel @xlBase -WorksheetName 'NOT FOUND - Action Required' `
        -Title "These destination mailboxes could not be found - verify or remove from batch"
}

Write-Log "  Excel: $outXlsx"
Write-Log "  Log:   $logFile"

# =============================================================================
# SECTION 7  -  Final summary
# =============================================================================

Write-Log ""
Write-Log "================================================================" 'HEAD'
Write-Log "  VERIFICATION COMPLETE" 'HEAD'
Write-Log "  Checked:   $($results.Count)"
Write-Log "  FOUND:     $nFound  - destination exists exactly as listed"
Write-Log "  CHANGED:   $nChanged  - address may have changed (review required)"
Write-Log "  NOT FOUND: $nMissing  - no matching destination mailbox"
Write-Log "----------------------------------------------------------------"
if ($nChanged -gt 0) {
    Write-Log "  ACTION REQUIRED: $nChanged mailbox(es) appear to have changed." 'WARN'
    Write-Log "  Check the 'CHANGED - Needs Review' tab and update the override file." 'WARN'
}
if ($nMissing -gt 0) {
    Write-Log "  ACTION REQUIRED: $nMissing destination mailbox(es) not found." 'WARN'
    Write-Log "  Check the 'NOT FOUND - Action Required' tab." 'WARN'
    Write-Log "  Possible causes:" 'WARN'
    Write-Log "    - Mailbox was never provisioned at destination" 'WARN'
    Write-Log "    - Mailbox was renamed or given a different UPN" 'WARN'
    Write-Log "    - Mailbox is a different type (shared vs user) that requires" 'WARN'
    Write-Log "      different permissions to resolve via Get-Mailbox" 'WARN'
}
Write-Log "================================================================" 'HEAD'
