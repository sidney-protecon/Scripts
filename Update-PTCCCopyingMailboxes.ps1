#Requires -Version 5.1
<#
.SYNOPSIS
    Scans all Sharegate ZIP logs recursively, finds mailboxes still actively
    copying (Processing + started date + no ended date + no cancellation signal),
    and merges any new ones into the In-Progress tab of the override Excel file.

.DESCRIPTION
    This script does three things:

    1. SCAN  -  walks every subfolder under -ZipFolder looking for ZIP files
       that contain a 0_Summary CSV. In each CSV it finds rows where:
           Status  = "Processing"
           Started = has a value
           Ended   = blank
           AND the operation-level meta row does NOT say "cancelled"
       These are genuinely live/copying mailboxes at the time the ZIP was exported.

    2. COMPARE  -  loads the existing "In-Progress" tab from the override Excel
       and identifies:
           NEW   - copying mailboxes not yet in the tab (to be added)
           STALE - tab entries no longer found as actively copying in any ZIP
                   (to be removed - they have likely completed or been cancelled)

    3. UPDATE  -  rewrites the In-Progress tab with:
           - existing entries that are still actively copying (kept)
           - stale entries removed
           - new entries appended
       Every column of a kept row is preserved; new rows get Status, Source, Destination,
       Server and, where the tab has those columns, Started At and ZIP File.
       A timestamped backup is always saved before any changes are made.
       Supports -WhatIf (-DryRun does the same).

    OUTPUT  -  also writes a plain CSV report of what was found and what was added.

    RUN THIS whenever you download a fresh batch of ZIP files to keep the
    override Excel current, then re-run the Python analysis scripts with
    --overrides to pick up the updated live state.

.PARAMETER ZipFolder
    Root folder to scan recursively for ZIP files, for example the folder the ShareGate
    mailbox migration reports were downloaded into.

.PARAMETER OverridesFile
    Full path to the override workbook (for example ShareGate-Copying_and_Not_Started.xlsx).
    This file is updated in place (a backup is taken first).

.PARAMETER OutputFolder
    Where the scan report CSV and log are written.
    Default: same folder as OverridesFile.

.PARAMETER DryRun
    Scan and report but do NOT update the Excel file. Same as -WhatIf.

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    # Scan and update the override Excel
    .\Update-PTCCCopyingMailboxes.ps1 `
        -ZipFolder     'D:\Migration\MailboxReports' `
        -OverridesFile 'D:\Migration\ShareGate-Copying_and_Not_Started.xlsx'

.EXAMPLE
    # Preview - see what would be added and removed without changing the file
    .\Update-PTCCCopyingMailboxes.ps1 -ZipFolder 'D:\Migration\MailboxReports' `
        -OverridesFile 'D:\Migration\ShareGate-Copying_and_Not_Started.xlsx' -WhatIf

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

    REQUIREMENTS
    - Windows PowerShell 5.1 or PowerShell 7
    - ImportExcel module (auto-installed if missing):
        Install-Module -Name ImportExcel -Scope CurrentUser
    - The override Excel must have a sheet named one of:
        "In-Progress", "In Progress", "InProgress", or "Copying"
    - Does NOT require Sharegate to be installed - reads raw CSV inside ZIP files.

    Changelog
    2.0.0 (2026-12-09) Renamed from Update-CopyingMailboxes.ps1 (ProteconCorp, LLC naming); client paths
                       removed from the help. Bug fix: rewriting the In-Progress tab deleted every
                       data row and wrote back only Source, Destination and Server, so the Status
                       value and every other column of the kept rows (Started At, ZIP File, notes)
                       were wiped and the Started At/ZIP File found for new rows were never written;
                       kept rows are now written back whole and new rows fill Status, Started At
                       and ZIP File where the tab has those columns. Backup file name is
                       <name>_backup_<timestamp>.xlsx (was <name>._backup_...). -WhatIf/-Confirm
                       (-DryRun kept, same as -WhatIf); the log and report are still written under
                       -WhatIf. Summary CSV header parsed with the same quote-aware split as the
                       rows. An empty override tab no longer stops the run under strict mode. Exit
                       codes (0 done or no change, 1 failed), -Version/-v, Write-PTCCLog
                       (Write-Information/Write-Warning) instead of Write-Host, ASCII source,
                       labelled attribution block. Detection rules unchanged.
    1.x                Earlier versions were client-specific; their history is kept in the client
                       project records, not in this script.
#>

[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Container })]
    [string]$ZipFolder,

    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$OverridesFile,

    [Parameter(ParameterSetName = 'Run')]
    [string]$OutputFolder = "",

    [Parameter(ParameterSetName = 'Run')]
    [switch]$DryRun,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (-not $PSBoundParameters.ContainsKey('InformationAction')) { $InformationPreference = 'Continue' }

$ScriptName = 'Update-PTCCCopyingMailboxes'
$ScriptVersion = '2.0.0'
if ($Version) {
    Write-Output "$ScriptName $ScriptVersion"
    return
}
if ($DryRun) { $WhatIfPreference = $true }
$csvParams = @{ Encoding = 'UTF8' }
if ($PSVersionTable.PSEdition -eq 'Desktop') { $csvParams['NoTypeInformation'] = $true }
$ZipFolder = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ZipFolder)
$OverridesFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OverridesFile)

# =============================================================================
# SECTION 1  -  Setup
# =============================================================================

if (-not $OutputFolder) {
    $OutputFolder = Split-Path -Path $OverridesFile -Parent
}
$OutputFolder = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputFolder)
if (-not (Test-Path -LiteralPath $OutputFolder)) {
    $null = New-Item -ItemType Directory -Path $OutputFolder -Force -WhatIf:$false
}

$timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$logFile = Join-Path -Path $OutputFolder -ChildPath "UpdateCopying_$timestamp.txt"
$reportCsv = Join-Path -Path $OutputFolder -ChildPath "CopyingFound_$timestamp.csv"
$backupFile = Join-Path -Path (Split-Path -Path $OverridesFile -Parent) -ChildPath ('{0}_backup_{1}.xlsx' -f [System.IO.Path]::GetFileNameWithoutExtension($OverridesFile), $timestamp)

function Write-PTCCLog {
    param([AllowEmptyString()][string]$Message, [string]$Level = 'INFO')
    $ts = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $line = "[$ts] [$($Level.PadRight(5))] $Message"
    # -WhatIf:$false: the log is written in preview runs too.
    Add-Content -LiteralPath $logFile -Value $line -Encoding UTF8 -WhatIf:$false
    if ($Level -eq 'WARN') { Write-Warning -Message $line } else { Write-Information -MessageData $line }
}

function Split-PTCCCsvLine {
    param([AllowEmptyString()][string]$Line)
    return @($Line -split ',(?=(?:[^"]*"[^"]*")*[^"]*$)' | ForEach-Object -Process { $_.Trim('"').Trim() })
}

function Get-PTCCWorksheetLastColumn {
    param($Worksheet)
    if ($null -eq $Worksheet.Dimension) { return 0 }
    return [int]$Worksheet.Dimension.End.Column
}

function Get-PTCCWorksheetLastRow {
    param($Worksheet)
    if ($null -eq $Worksheet.Dimension) { return 0 }
    return [int]$Worksheet.Dimension.End.Row
}

# ImportExcel check / auto-install
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Information -MessageData 'ImportExcel not found - installing to CurrentUser scope...'
    Install-Module -Name ImportExcel -Scope CurrentUser -Force -AllowClobber -WhatIf:$false
}
Import-Module -Name ImportExcel -ErrorAction Stop

Write-PTCCLog -Message "================================================================" -Level HEAD
Write-PTCCLog -Message "  $ScriptName v$ScriptVersion" -Level HEAD
Write-PTCCLog -Message "  ZIP folder:     $ZipFolder"
Write-PTCCLog -Message "  Overrides file: $OverridesFile"
if ($WhatIfPreference) { Write-PTCCLog -Message '  Mode: preview (-WhatIf/-DryRun) - Excel will NOT be modified' -Level WARN }
Write-PTCCLog -Message "================================================================" -Level HEAD
# =============================================================================
# SECTION 2  -  Load existing In-Progress entries from override Excel
# =============================================================================

Write-PTCCLog -Message ""
Write-PTCCLog -Message "Loading existing In-Progress entries from override Excel..."
$ipTabNames = @('In-Progress', 'In Progress', 'InProgress', 'Copying')
$existingCopyingEmails = [System.Collections.Generic.HashSet[string]]::new(
    [System.StringComparer]::OrdinalIgnoreCase
)
$existingRows = [System.Collections.Generic.List[PSObject]]::new()
$ipTabName    = $null

$xl = Open-ExcelPackage -Path $OverridesFile

foreach ($ws in $xl.Workbook.Worksheets) {
    if ($ipTabNames -notcontains $ws.Name) { continue }
    $ipTabName = $ws.Name
    Write-PTCCLog -Message "  Found tab: '$ipTabName'"
    # Find header row columns
    $srcCol = $null; $dstCol = $null; $srvCol = $null
    for ($c = 1; $c -le (Get-PTCCWorksheetLastColumn -Worksheet $ws); $c++) {
        $h = ([string]$ws.Cells[1, $c].Text).Trim().ToLower()
        if ($h -match 'source|srcsmtp') { $srcCol = $c }
        if ($h -match 'dest|dstsmtp|destination') { $dstCol = $c }
        if ($h -match 'server') { $srvCol = $c }
    }
    if (-not $srcCol) { Write-PTCCLog -Message "  No source column in '$($ws.Name)' - skipping" -Level WARN; continue }

    for ($row = 2; $row -le (Get-PTCCWorksheetLastRow -Worksheet $ws); $row++) {
        $src = ([string]$ws.Cells[$row, $srcCol].Text).Trim()
        $dst = if ($dstCol) { $ws.Cells[$row, $dstCol].Text.Trim() } else { '' }
        $srv = if ($srvCol) { $ws.Cells[$row, $srvCol].Text.Trim() } else { '' }
        if (-not $src -or $src.ToLower() -eq 'nan') { continue }

        [void]$existingCopyingEmails.Add($src)
        $existingRows.Add([PSCustomObject]@{
            Status      = 'In Progress'
            Source      = $src
            Destination = $dst
            Server      = $srv
        })
    }
    break
}

Close-ExcelPackage $xl -NoSave
Write-PTCCLog -Message "  $($existingCopyingEmails.Count) existing In-Progress entries loaded."
# =============================================================================
# SECTION 3  -  Scan all ZIPs recursively
# =============================================================================

Write-PTCCLog -Message ""
Write-PTCCLog -Message "Scanning ZIPs recursively under: $ZipFolder"
$zipFiles = @(Get-ChildItem -LiteralPath $ZipFolder -Recurse -File |
        Where-Object -FilterScript { $_.Extension -eq '.zip' } | Sort-Object -Property FullName)
Write-PTCCLog -Message "  Found $($zipFiles.Count) ZIP file(s)."
# Results collectors
$foundCopying = [System.Collections.Generic.List[PSObject]]::new()
$zipsScanned  = 0
$zipsSkipped  = 0

Add-Type -AssemblyName System.IO.Compression.FileSystem

foreach ($zipFile in $zipFiles) {
    $zipsScanned++
    $zipPath = $zipFile.FullName

    try {
        $archive = [System.IO.Compression.ZipFile]::OpenRead($zipPath)
    }
    catch {
        Write-PTCCLog -Message "  SKIP (bad ZIP): $($zipFile.Name)" -Level WARN
        $zipsSkipped++
        continue
    }

    # Find the 0_Summary CSV entry
    $summaryEntry = $archive.Entries |
        Where-Object { $_.Name -match '(?i)0_summary' -and $_.Name -match '\.csv$' } |
        Select-Object -First 1

    if (-not $summaryEntry) {
        $archive.Dispose()
        continue
    }

    # Read CSV content
    try {
        $stream    = $summaryEntry.Open()
        $reader    = [System.IO.StreamReader]::new($stream, [System.Text.Encoding]::UTF8)
        $csvText   = $reader.ReadToEnd()
        $reader.Dispose()
        $stream.Dispose()
    }
    catch {
        $archive.Dispose()
        Write-PTCCLog -Message "  SKIP (read error): $($zipFile.Name): $($_.Exception.Message)" -Level WARN
        $zipsSkipped++
        continue
    }

    $archive.Dispose()

    # Parse CSV
    $csvLines = @($csvText -split '\r?\n' | Where-Object { $_.Trim() -ne '' })
    if ($csvLines.Count -lt 2) { continue }

    # Parse header
    $headerLine = $csvLines[0]
    $headers    = Split-PTCCCsvLine -Line $headerLine

    $idxStatus  = [Array]::IndexOf($headers, 'Status')
    $idxStarted = [Array]::IndexOf($headers, 'Started')
    $idxEnded   = [Array]::IndexOf($headers, 'Ended')
    $idxUser    = [Array]::IndexOf($headers, 'User name')
    $idxEmail   = [Array]::IndexOf($headers, 'Email address')
    $idxDest    = [Array]::IndexOf($headers, 'Destination email address')
    $idxDetails = [Array]::IndexOf($headers, 'Details')

    if ($idxStatus -lt 0 -or $idxEmail -lt 0) { continue }

    # Find meta row to check for cancellation signal
    $metaCancelled = $false
    foreach ($line in $csvLines[1..($csvLines.Count-1)]) {
        $fields = Split-PTCCCsvLine -Line $line
        if ($idxUser -ge 0 -and $idxUser -lt $fields.Count) {
            $userName = $fields[$idxUser].ToLower().Trim()
            if ($userName -eq 'mailbox copy') {
                $detailText = if ($idxDetails -ge 0 -and $idxDetails -lt $fields.Count) {
                    $fields[$idxDetails].ToLower()
                } else { '' }
                $statusText = if ($idxStatus -ge 0 -and $idxStatus -lt $fields.Count) {
                    $fields[$idxStatus].ToLower()
                } else { '' }
                $metaCancelled = ($detailText -match 'cancelled|canceled') -or
                                 ($statusText -match 'cancelled|canceled')
                break
            }
        }
    }

    # If meta says cancelled, ALL Processing rows in this ZIP are cancelled - skip
    if ($metaCancelled) { continue }

    # Extract server name from ZIP filename
    $serverName  = 'Unknown'
    $zipBaseName = $zipFile.BaseName
    if ($zipBaseName -match '(?i)server[\s_-]*(\d+)') {
        $serverName = "SERVER$($Matches[1])"
    }

    # Now find Processing rows with no Ended date
    foreach ($line in $csvLines[1..($csvLines.Count-1)]) {
        $fields = Split-PTCCCsvLine -Line $line

        if ($fields.Count -le [Math]::Max($idxStatus, $idxEmail)) { continue }

        $userName = if ($idxUser -ge 0 -and $idxUser -lt $fields.Count) {
            $fields[$idxUser].ToLower().Trim()
        } else { '' }

        # Skip the meta row
        if ($userName -eq 'mailbox copy') { continue }

        $rowStatus  = if ($idxStatus  -lt $fields.Count) { $fields[$idxStatus].Trim()  } else { '' }
        $rowEnded   = if ($idxEnded   -ge 0 -and $idxEnded   -lt $fields.Count) { $fields[$idxEnded].Trim()   } else { '' }
        $rowStarted = if ($idxStarted -ge 0 -and $idxStarted -lt $fields.Count) { $fields[$idxStarted].Trim() } else { '' }
        $srcEmail   = if ($idxEmail   -lt $fields.Count) { $fields[$idxEmail].Trim()   } else { '' }
        $dstEmail   = if ($idxDest    -ge 0 -and $idxDest    -lt $fields.Count) { $fields[$idxDest].Trim()    } else { '' }

        # THE KEY FILTER:
        # Status = Processing AND Started has value AND Ended is blank
        $isProcessing = $rowStatus -imatch '^processing$|^in progress$'
        $hasStarted   = $rowStarted -ne '' -and $rowStarted -notmatch '^\s*$'
        $noEnded      = $rowEnded -eq '' -or $rowEnded -match '^\s*$'

        if (-not $isProcessing -or -not $hasStarted -or -not $noEnded) { continue }
        if (-not $srcEmail) { continue }

        # Clean Disabled_ prefix
        $srcClean = $srcEmail -replace '(?i)^disabled_', ''

        $foundCopying.Add([PSCustomObject]@{
            SourceEmail    = $srcClean
            DestEmail      = $dstEmail
            Server         = $serverName
            StartedAt      = $rowStarted
            ZipFile        = $zipFile.Name
            ZipPath        = $zipFile.DirectoryName
            IsNew          = -not $existingCopyingEmails.Contains($srcClean)
        })
    }
}

Write-PTCCLog -Message "  Scanned: $zipsScanned ZIP(s), Skipped: $zipsSkipped"
# Deduplicate found entries - keep latest started date per source email
$foundByEmail = @($foundCopying |
    Sort-Object -Property SourceEmail, StartedAt |
    Group-Object -Property SourceEmail |
    ForEach-Object {
        # Last entry per email = latest started date
        $_.Group | Select-Object -Last 1
    })

$newEntries     = @($foundByEmail | Where-Object { $_.IsNew })
$alreadyKnown   = @($foundByEmail | Where-Object { -not $_.IsNew })

# Entries in the Excel that are NO LONGER found as actively copying in any ZIP
# These have either completed, been cancelled, or the ZIP hasn't been exported yet.
$staleEmails = @($existingCopyingEmails | Where-Object {
    $email = $_
    -not ($foundByEmail | Where-Object { $_.SourceEmail -ieq $email })
})

Write-PTCCLog -Message ""
Write-PTCCLog -Message "================================================================" -Level HEAD
Write-PTCCLog -Message "  SCAN RESULTS" -Level HEAD
Write-PTCCLog -Message "  Total unique actively-copying mailboxes found: $($foundByEmail.Count)"
Write-PTCCLog -Message "  Already in In-Progress tab:  $($alreadyKnown.Count)"
Write-PTCCLog -Message "  NEW - not yet in Excel:      $($newEntries.Count)"
Write-PTCCLog -Message "  STALE - in Excel but no longer copying: $($staleEmails.Count)"
Write-PTCCLog -Message "================================================================" -Level HEAD
if ($foundByEmail.Count -gt 0) {
    Write-PTCCLog -Message ""
    Write-PTCCLog -Message "All found (actively copying at ZIP export time):"
    foreach ($e in $foundByEmail | Sort-Object SourceEmail) {
        $tag = if ($e.IsNew) { '[NEW]  ' } else { '       ' }
        Write-PTCCLog -Message "  $tag $($e.SourceEmail)  ->  $($e.DestEmail)  ($($e.Server))"
    }
}

if ($staleEmails.Count -gt 0) {
    Write-PTCCLog -Message ""
    Write-PTCCLog -Message "STALE entries - in Excel but NOT found as actively copying in any ZIP:" -Level WARN
    foreach ($e in $staleEmails | Sort-Object) {
        Write-PTCCLog -Message "  [REMOVE]  $e" -Level WARN
    }
    Write-PTCCLog -Message "  NOTE: These may have completed, been cancelled, or be in a ZIP not yet downloaded." -Level WARN
}

$hasChanges = ($newEntries.Count -gt 0) -or ($staleEmails.Count -gt 0)

if (-not $hasChanges) {
    Write-PTCCLog -Message ""
    Write-PTCCLog -Message "No changes needed. Override Excel is already up to date." -Level OK
    $foundByEmail | Export-Csv -LiteralPath $reportCsv @csvParams -WhatIf:$false
    Write-PTCCLog -Message "Report written: $reportCsv"
    exit 0
}

Write-PTCCLog -Message ""
if ($newEntries.Count -gt 0) {
    Write-PTCCLog -Message "NEW entries to add to In-Progress tab:" -Level NEW
    foreach ($e in $newEntries) {
        Write-PTCCLog -Message "  $($e.SourceEmail)  ->  $($e.DestEmail)  ($($e.Server))  started=$($e.StartedAt)" -Level NEW
    }
}

# =============================================================================
# SECTION 4  -  Update the override Excel
# =============================================================================

if (-not $PSCmdlet.ShouldProcess($OverridesFile, "Update In-Progress tab (add $($newEntries.Count), remove $($staleEmails.Count); backup first)")) {
    Write-PTCCLog -Message ""
    Write-PTCCLog -Message "Preview (-WhatIf/-DryRun) - Excel NOT updated." -Level WARN
    Write-PTCCLog -Message "  Would ADD:    $($newEntries.Count) new entry(s)" -Level WARN
    Write-PTCCLog -Message "  Would REMOVE: $($staleEmails.Count) stale entry(s)" -Level WARN
    $foundByEmail | Export-Csv -LiteralPath $reportCsv @csvParams -WhatIf:$false
    Write-PTCCLog -Message "Report written: $reportCsv"
    exit 0
}

try {
    # Backup first
    Write-PTCCLog -Message ""
    Write-PTCCLog -Message "Backing up original Excel..."
    Copy-Item -LiteralPath $OverridesFile -Destination $backupFile -Force
    Write-PTCCLog -Message "  Backup: $backupFile" -Level OK
    Write-PTCCLog -Message "Updating override Excel..."
    $xlPkg = Open-ExcelPackage -Path $OverridesFile
    $ipWs = $null
    foreach ($ws in $xlPkg.Workbook.Worksheets) {
        if ($ipTabNames -contains $ws.Name) { $ipWs = $ws; break }
    }
    if (-not $ipWs) {
        $ipWs = $xlPkg.Workbook.Worksheets.Add('In-Progress')
        $ipTabName = 'In-Progress'
        $defaultHeaders = @('Status', 'Source', 'Destination', 'Server', 'Started At', 'ZIP File')
        for ($c = 0; $c -lt $defaultHeaders.Count; $c++) { $ipWs.Cells[1, ($c + 1)].Value = $defaultHeaders[$c] }
        Write-PTCCLog -Message "  Created new 'In-Progress' tab with headers." -Level WARN
    }

    # Column positions (by header text)
    $lastCol = Get-PTCCWorksheetLastColumn -Worksheet $ipWs
    $colStatus = 0; $colSrc = 0; $colDst = 0; $colSrv = 0; $colStarted = 0; $colZip = 0
    for ($c = 1; $c -le $lastCol; $c++) {
        $h = ([string]$ipWs.Cells[1, $c].Text).Trim().ToLower()
        if (-not $colStatus -and $h -eq 'status') { $colStatus = $c }
        if (-not $colSrc -and $h -match 'source|srcsmtp') { $colSrc = $c }
        if (-not $colDst -and $h -match 'dest|dstsmtp|destination') { $colDst = $c }
        if (-not $colSrv -and $h -match 'server') { $colSrv = $c }
        if (-not $colStarted -and $h -match 'started') { $colStarted = $c }
        if (-not $colZip -and $h -match 'zip') { $colZip = $c }
    }
    if (-not $colSrc) { throw "The '$ipTabName' tab has no Source column header; nothing was changed." }

    $staleSet = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($e in $staleEmails) { [void]$staleSet.Add([string]$e) }

    # Rows to keep: every column of existing rows that are still copying (stale rows dropped)
    $keepRows = [System.Collections.Generic.List[object[]]]::new()
    $lastRow = Get-PTCCWorksheetLastRow -Worksheet $ipWs
    for ($row = 2; $row -le $lastRow; $row++) {
        $src = ([string]$ipWs.Cells[$row, $colSrc].Text).Trim()
        if (-not $src -or $src.ToLower() -eq 'nan') { continue }
        if ($staleSet.Contains($src)) { continue }
        $values = New-Object -TypeName 'object[]' -ArgumentList $lastCol
        for ($c = 1; $c -le $lastCol; $c++) { $values[$c - 1] = $ipWs.Cells[$row, $c].Value }
        $keepRows.Add($values)
    }
    # New rows
    foreach ($entry in ($newEntries | Sort-Object -Property SourceEmail)) {
        $values = New-Object -TypeName 'object[]' -ArgumentList $lastCol
        if ($colStatus) { $values[$colStatus - 1] = 'In Progress' }
        $values[$colSrc - 1] = $entry.SourceEmail
        if ($colDst) { $values[$colDst - 1] = $entry.DestEmail }
        if ($colSrv) { $values[$colSrv - 1] = $entry.Server }
        if ($colStarted) { $values[$colStarted - 1] = $entry.StartedAt }
        if ($colZip) { $values[$colZip - 1] = $entry.ZipFile }
        $keepRows.Add($values)
    }

    # Clear all data rows (keep header row 1), then write the kept rows back whole
    if ($lastRow -ge 2) {
        $ipWs.DeleteRow(2, $lastRow - 1)
    }
    $writeRow = 2
    foreach ($values in $keepRows) {
        for ($c = 1; $c -le $lastCol; $c++) { $ipWs.Cells[$writeRow, $c].Value = $values[$c - 1] }
        $writeRow++
    }

    $xlPkg.Save()
    Close-ExcelPackage $xlPkg -NoSave
}
catch {
    Write-PTCCLog -Message "Updating the override Excel failed: $($_.Exception.Message). The backup is at $backupFile." -Level ERROR
    exit 1
}

$removed = $staleEmails.Count
$added   = $newEntries.Count
Write-PTCCLog -Message "  REMOVED: $removed stale entry(s) no longer actively copying." -Level OK
Write-PTCCLog -Message "  ADDED:   $added new entry(s)." -Level OK
Write-PTCCLog -Message "  TOTAL:   $($keepRows.Count) entry(s) now in '$ipTabName' tab." -Level OK
Write-PTCCLog -Message "  Override Excel saved: $OverridesFile" -Level OK
# =============================================================================
# SECTION 5  -  Write report CSV
# =============================================================================

$foundByEmail | Select-Object SourceEmail, DestEmail, Server, StartedAt,
    @{N='IsNew';E={$_.IsNew}}, ZipFile, ZipPath |
    Export-Csv -LiteralPath $reportCsv @csvParams

Write-PTCCLog -Message ""
Write-PTCCLog -Message "================================================================" -Level HEAD
Write-PTCCLog -Message "  COMPLETE" -Level HEAD
Write-PTCCLog -Message "  ZIPs scanned:      $zipsScanned"
Write-PTCCLog -Message "  Copying found:     $($foundByEmail.Count)"
Write-PTCCLog -Message "  Already known:     $($alreadyKnown.Count)"
Write-PTCCLog -Message "  NEW added:         $added"
Write-PTCCLog -Message "  STALE removed:     $removed"
Write-PTCCLog -Message "  Remaining in tab:  $($keepRows.Count)"
Write-PTCCLog -Message "  Backup:  $backupFile"
Write-PTCCLog -Message "  Report:  $reportCsv"
Write-PTCCLog -Message "  Log:     $logFile"
Write-PTCCLog -Message "================================================================" -Level HEAD
Write-PTCCLog -Message ""
Write-PTCCLog -Message "NEXT STEP: Re-run the Python analysis scripts with --overrides"
Write-PTCCLog -Message "to pick up the updated In-Progress entries:"
Write-PTCCLog -Message ""
Write-PTCCLog -Message "  python sharegate_migration_analyzer.py --folder [ZIPs] --overrides [Excel] --output dashboard.html"
Write-PTCCLog -Message "  python sharegate_excel_report.py        --folder [ZIPs] --overrides [Excel] --output report.xlsx"
exit 0

# End of Script
