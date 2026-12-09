#Requires -Version 5.1

<#
.SYNOPSIS
    Scans local, non-synced folders on a work laptop (for example a device issued for an
    engagement) for candidate .ps1/.py script files whose names match a keyword list.
    Read-only: deletes nothing.
.DESCRIPTION
    Phase 1 of a three-phase cleanup workflow (Scan -> Execute -> Report).

    Recurses through the specified root folders looking for .ps1 and .py files
    whose filename contains any keyword from a High-Confidence or Low-Confidence
    list. Every match is written to a CSV "candidates" file with an empty
    Approved column that the operator must fill in by hand (Y/N) before Phase 2
    (Invoke-IPCleanupExecute.ps1) will act on it. The CSV columns are unchanged from 1.x, so
    the execute and manifest steps read it as before.

    This script never deletes, moves, or modifies any file. It only reads
    directory listings and filenames.

    Confidence tiers:
      High : Keraunos, T2T, sessions, session, ShareGate, Migration, plus any
             project-specific words from -AdditionalKeyword or the client profile
             (IPCleanup.AdditionalKeywords)
      Low  : SG, build
             (short/common substrings -- flagged separately so they are never
             silently approved alongside the high-confidence matches)

    Excluded from all scans regardless of keyword match:
      - Any path containing \WindowsPowerShell\ or \PowerShell\ (module/profile
        folders)
      - Any path containing \Microsoft\ , \Office\ , \OneDrive - ... \Templates\
      - Any path under Program Files, Program Files (x86), or Windows
.PARAMETER RootPath
    One or more root folders to scan. Defaults to Documents, Downloads, and
    Desktop under the current user profile.
.PARAMETER AdditionalExtensions
    Optional. By default only .ps1 and .py files are matched. Use this to
    explicitly opt in to additional extensions when you know specific
    non-script files carry your own IP (for example, JSON/bundle files
    produced by your own tooling that embed its schema or metadata). This
    is deliberately opt-in rather than automatic: widening the match by
    keyword alone (without this parameter) is exactly the bug this version
    fixed, so any extension beyond .ps1/.py must be named explicitly here.
    Example: -AdditionalExtensions '.json'
.PARAMETER AdditionalKeyword
    Optional extra high-confidence keywords, for example project or package codes used in
    your own script names for one engagement. Added to the built-in list.

.PARAMETER ProfilePath
    Optional client profile (.psd1, profile format 1). Its IPCleanup.AdditionalKeywords list is
    added to the built-in high-confidence keywords (together with -AdditionalKeyword).

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.PARAMETER OutputPath
    Folder where the candidates CSV and scan log will be written. Defaults to
    a CleanupManifests folder under Documents, which is intentionally excluded
    from the scan itself so it is never picked up as a candidate.
.EXAMPLE
    .\Invoke-PTCCIPCleanupScan.ps1
    Scans the default folders for .ps1/.py only and writes a candidates CSV
    for manual review.
.EXAMPLE
    .\Invoke-PTCCIPCleanupScan.ps1 -AdditionalExtensions '.json'
    Also matches .json files against the keyword list, in addition to the
    default .ps1/.py. Use only when you know specific non-script files carry
    your own IP -- the resulting candidates still require the same manual
    Approved = Y review as everything else.
.EXAMPLE
    .\Invoke-PTCCIPCleanupScan.ps1 -RootPath 'C:\Users\me\Documents' -Verbose
    Scans only Documents, with verbose per-file logging.
.EXAMPLE
    .\Invoke-PTCCIPCleanupScan.ps1 -ProfilePath 'C:\Data\Contoso\ClientProfile.psd1' -AdditionalKeyword 'CTO-Batch'
    Adds the client profile's keywords and one extra keyword to the built-in list.
.EXAMPLE
    .\Invoke-PTCCIPCleanupScan.ps1 -Version
    Prints the script version and exits without scanning.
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

    Changelog
    2.0.0 (2026-12-09) Renamed from Invoke-IPCleanupScan.ps1 (ProteconCorp, LLC naming) and made
                       client-neutral: the two engagement-specific keywords are no longer built in;
                       they come from -AdditionalKeyword or IPCleanup.AdditionalKeywords in a
                       client profile (-ProfilePath). Default matching therefore no longer includes
                       them. -v alias for -Version; Export-Csv -NoTypeInformation passed only on
                       Windows PowerShell 5.1; labelled attribution block. CSV columns unchanged.
    1.1.0              Added -AdditionalExtensions for explicit opt-in matching of extensions
                       beyond .ps1/.py; the post-scan safety assertion validates against the
                       configured extension set.
    1.0.1              Fixed Get-ChildItem -Include being ignored with -LiteralPath -Recurse
                       (files of any extension matched); explicit Where-Object extension filter
                       plus a post-scan assertion that stops before the CSV is written.
    1.0.0              Initial version.

    This script requires no administrator rights. It only reads file
    attributes in folders the current user already owns.

    Manual step required after running this script:
      Open the candidates CSV, set the Approved column to Y for every row you
      want deleted in Phase 2, and leave it blank/N for everything else.
      Rows with Confidence = Low are common short substrings (SG, build) and
      should be reviewed individually -- do not bulk-approve them.
#>

[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string[]]$RootPath = @(
        (Join-Path $env:USERPROFILE 'Documents'),
        (Join-Path $env:USERPROFILE 'Downloads'),
        (Join-Path $env:USERPROFILE 'Desktop')
    ),

    [string[]]$AdditionalExtensions = @(),

    [ValidateNotNullOrEmpty()]
    [string]$OutputPath = (Join-Path (Join-Path $env:USERPROFILE 'Documents') 'CleanupManifests'),

    [string[]]$AdditionalKeyword = @(),

    [string]$ProfilePath,

    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$ScriptVersion = '2.0.0'

function Write-VersionBanner {
    Write-Output "Invoke-PTCCIPCleanupScan.ps1 - Version $ScriptVersion"
}

if ($Version) {
    Write-VersionBanner
    return
}

Write-VersionBanner
Write-Output "Started: $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz'))"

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

# ---------------------------------------------------------------------------
# Keyword definitions
# ---------------------------------------------------------------------------

$HighConfidenceKeywords = @(
    'Keraunos',
    'T2T',
    'sessions',
    'session',
    'ShareGate',
    'Migration'
)

# Engagement-specific keywords: parameter plus client profile (IPCleanup.AdditionalKeywords).
$extraKeywords = [System.Collections.Generic.List[string]]::new()
foreach ($kw in $AdditionalKeyword) { if (-not [string]::IsNullOrWhiteSpace($kw)) { $extraKeywords.Add($kw.Trim()) } }
if ($ProfilePath) {
    $clientProfile = Import-PTCCClientProfile -Path $ProfilePath
    foreach ($kw in @(Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'IPCleanup.AdditionalKeywords' -Default @())) {
        if (-not [string]::IsNullOrWhiteSpace([string]$kw)) { $extraKeywords.Add(([string]$kw).Trim()) }
    }
}
foreach ($kw in $extraKeywords) {
    if ($HighConfidenceKeywords -notcontains $kw) { $HighConfidenceKeywords += $kw }
}
if ($extraKeywords.Count -gt 0) {
    Write-Output "High-confidence keywords: $($HighConfidenceKeywords -join ', ')"
}

$LowConfidenceKeywords = @(
    'SG',
    'build'
)

$ExcludedPathFragments = @(
    '\WindowsPowerShell\',
    '\PowerShell\',
    '\Microsoft\',
    '\Office\',
    '\Templates\',
    '\Program Files\',
    '\Program Files (x86)\',
    '\Windows\'
)

$AllowedExtensions = @('.ps1', '.py') + $AdditionalExtensions
if ($AdditionalExtensions.Count -gt 0) {
    Write-Output "Extension scope widened by explicit opt-in. Matching: $($AllowedExtensions -join ', ')"
    Write-Output ''
}

# ---------------------------------------------------------------------------
# Setup
# ---------------------------------------------------------------------------

if (-not (Test-Path -LiteralPath $OutputPath)) {
    New-Item -Path $OutputPath -ItemType Directory -Force | Out-Null
}

$timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$candidatesPath = Join-Path $OutputPath "IPCleanup-Candidates-$timestamp.csv"
$scanLogPath = Join-Path $OutputPath "IPCleanup-ScanLog-$timestamp.txt"

function Write-ScanLog {
    param([string]$Message, [string]$Level = 'INFO')
    $line = "[{0}] [{1}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Add-Content -Path $scanLogPath -Value $line -Encoding UTF8
    switch ($Level) {
        'WARN'  { Write-Warning $Message }
        'ERROR' { Write-Warning $Message }
        default { Write-Verbose $Message }
    }
}

function Test-ExcludedPath {
    param([string]$Path)
    foreach ($fragment in $ExcludedPathFragments) {
        if ($Path -like "*$fragment*") {
            return $true
        }
    }
    return $false
}

function Get-MatchedKeyword {
    param([string]$FileName)
    foreach ($kw in $HighConfidenceKeywords) {
        if ($FileName -like "*$kw*") {
            return [PSCustomObject]@{ Keyword = $kw; Confidence = 'High' }
        }
    }
    foreach ($kw in $LowConfidenceKeywords) {
        if ($FileName -like "*$kw*") {
            return [PSCustomObject]@{ Keyword = $kw; Confidence = 'Low' }
        }
    }
    return $null
}

# ---------------------------------------------------------------------------
# Scan
# ---------------------------------------------------------------------------

Write-ScanLog "Scan started. Roots: $($RootPath -join '; ')"
Write-Output "Scanning $($RootPath.Count) root folder(s) for .ps1 / .py candidates..."
Write-Output "Output folder: $OutputPath"
Write-Output ''

$results = [System.Collections.Generic.List[object]]::new()
$scannedCount = 0
$matchedCount = 0

foreach ($root in $RootPath) {
    if (-not (Test-Path -LiteralPath $root)) {
        Write-ScanLog "Root path not found, skipping: $root" -Level 'WARN'
        continue
    }

    Write-ScanLog "Scanning root: $root"

    try {
        $files = Get-ChildItem -LiteralPath $root -Recurse -File -ErrorAction SilentlyContinue | Where-Object { $AllowedExtensions -contains $_.Extension }
    }
    catch {
        Write-ScanLog "Error enumerating $root : $($_.Exception.Message)" -Level 'ERROR'
        continue
    }

    $fileArray = @($files)
    $total = $fileArray.Count
    $i = 0

    foreach ($file in $fileArray) {
        $i++
        $scannedCount++

        if ($total -gt 20) {
            Write-Progress -Activity "Scanning $root" -Status $file.Name -PercentComplete (($i / $total) * 100)
        }

        if (Test-ExcludedPath -Path $file.FullName) {
            continue
        }

        $match = Get-MatchedKeyword -FileName $file.Name
        if ($null -ne $match) {
            $matchedCount++
            $results.Add([PSCustomObject]@{
                FullName      = $file.FullName
                FileName      = $file.Name
                Extension     = $file.Extension
                Keyword       = $match.Keyword
                Confidence    = $match.Confidence
                SizeBytes     = $file.Length
                LastWriteTime = $file.LastWriteTimeUtc.ToString('yyyy-MM-dd HH:mm:ss')
                Approved      = ''
            })
            Write-ScanLog "Match [$($match.Confidence)] keyword '$($match.Keyword)': $($file.FullName)"
        }
    }

    if ($total -gt 20) {
        Write-Progress -Activity "Scanning $root" -Completed
    }
}

$badExtensions = @($results | Where-Object { $AllowedExtensions -notcontains $_.Extension })
if ($badExtensions.Count -gt 0) {
    Write-ScanLog "SAFETY CHECK FAILED: $($badExtensions.Count) result(s) have an extension outside the configured set ($($AllowedExtensions -join ', ')). Aborting before writing candidates CSV." -Level 'ERROR'
    foreach ($b in $badExtensions) {
        Write-ScanLog "  Unexpected extension '$($b.Extension)': $($b.FullName)" -Level 'ERROR'
    }
    throw "Safety check failed: $($badExtensions.Count) file(s) outside the configured extension set matched the scan filter. No CSV was written. See scan log: $scanLogPath"
}

$csvParams = @{ Path = $candidatesPath; Encoding = 'UTF8' }
if ($PSVersionTable.PSEdition -eq 'Desktop') { $csvParams['NoTypeInformation'] = $true }
$results | Sort-Object -Property Confidence, FileName | Export-Csv @csvParams

# ---------------------------------------------------------------------------
# Summary
# ---------------------------------------------------------------------------

$highCount = @($results | Where-Object { $_.Confidence -eq 'High' }).Count
$lowCount = @($results | Where-Object { $_.Confidence -eq 'Low' }).Count

Write-Output ''
Write-Output '==================== SCAN SUMMARY ===================='
Write-Output "Files scanned        : $scannedCount"
Write-Output "Candidates found     : $matchedCount"
Write-Output "  High confidence    : $highCount"
Write-Output "  Low confidence     : $lowCount  (SG / build -- review individually)"
Write-Output "Candidates CSV       : $candidatesPath"
Write-Output "Scan log             : $scanLogPath"
Write-Output '========================================================'
Write-Output ''
Write-Output 'NEXT STEP: Open the candidates CSV. For each row you want deleted,'
Write-Output 'set the Approved column to Y. Leave it blank for anything to keep.'
Write-Output 'Then run Invoke-IPCleanupExecute.ps1 -CandidatesCsv "<path>" -WhatIf'
Write-Output 'first to confirm, then again without -WhatIf to actually delete.'
Write-Output ''

Write-Output "Ended: $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz'))"
Write-VersionBanner

# End of Script