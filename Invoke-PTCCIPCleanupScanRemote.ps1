#Requires -Version 5.1

<#
.SYNOPSIS
    Scans Documents, Desktop, and Downloads on the orchestration server (locally) and the
    remaining migration servers (via WinRM) for .ps1/.py files matching the
    IP cleanup keyword list. Read-only: deletes nothing, changes nothing.
.DESCRIPTION
    Phase 1 (remote fan-out variant) of the IP cleanup workflow.

    Run this from the orchestration server (the local server), or from any host with WinRM
    access to the targets -- if the running host is not itself one of the
    target servers, the local-scan step is simply skipped and all targets
    are scanned remotely instead.

    Target servers are resolved in this priority order:
      1. -ComputerName, if supplied explicitly.
      2. -ServerInventoryCsv, if supplied: reads the FQDN column directly
         (recommended -- avoids guessing hostnames from a naming pattern
         that may not match reality). Expected columns: FQDN, Label, Alias,
         Notes, Skip. Rows where Skip is non-blank are excluded and logged
         with their reason; Label/Alias are carried through into output for
         readable reporting alongside the real FQDN.
      3. -DomainSuffix pattern fallback: builds SERVER01.<DomainSuffix>
         through SERVERnn.<DomainSuffix> (nn = -FallbackServerCount). This is
         a guess and should only be used when no real inventory file is
         available -- in practice it produced DNS failures for every server,
         because "SERVER01".."SERVER24" turned out to be inventory labels, not
         real hostnames (the real FQDNs followed an unrelated naming scheme).

    Scope is deliberately narrow by default: .ps1 and .py files only, matched
    by filename against the same keyword list used by Invoke-PTCCIPCleanupScan.ps1 (the local
    laptop version of this workflow): the built-in ProteconCorp, LLC tool words plus any
    project words from -AdditionalKeyword or the client profile (IPCleanup.AdditionalKeywords). Logs, CSVs, Excel files, zip bundles, and any other
    output files are excluded by default, because those are presumed to be
    client migration records rather than your own script IP. Use
    -AdditionalExtensions to explicitly opt in to specific additional
    extensions when you know certain non-script files carry your own IP
    (for example, bundle files your own tooling produced that embed its
    schema or metadata) -- this must be named explicitly and is never
    inferred automatically.

    Pre-flight validation runs before any scan attempt: each target hostname
    is resolved via DNS and tested with Test-WSMan. Unreachable or
    unresolvable hosts are reported as a distinct category up front rather
    than failing partway through a long run. Malformed FQDNs in your server
    list (e.g. a missing dot) will show up here as a resolution failure, not
    a silent skip.

    This script performs no deletion, no overwrite, and no file
    modification of any kind, locally or remotely. It only reads directory
    listings and filenames. A companion execute script (not part of this
    script) would be needed for any deletion phase, and would require its
    own explicit approval step exactly like the laptop workflow.
.PARAMETER ComputerName
    Explicit list of FQDNs to scan remotely. Takes priority over
    -ServerInventoryCsv and -DomainSuffix if supplied.
.PARAMETER ServerInventoryCsv
    Recommended. Path to a CSV with an FQDN column (Label, Alias, Notes,
    Skip columns are optional but used for reporting/filtering if present).
    Rows with a non-blank Skip value are excluded and logged with the
    reason. This is the safest way to target real servers, since it reads
    actual hostnames rather than guessing a naming pattern.
.PARAMETER AdditionalExtensions
    Optional. By default only .ps1 and .py files are matched, across the
    local server and every remote target. Use this to explicitly opt in to
    additional extensions when you know specific non-script files carry
    your own IP. Example: -AdditionalExtensions '.json'
.PARAMETER DomainSuffix
    Fallback only. The DNS suffix used to build guessed FQDNs
    (SERVERnn.<DomainSuffix>, for example SERVER01.corp.contoso.com for
    'corp.contoso.com') when neither -ComputerName nor -ServerInventoryCsv is
    supplied. Prefer -ServerInventoryCsv whenever a real inventory file exists.
.PARAMETER FallbackServerCount
    Fallback only. How many SERVERnn names -DomainSuffix builds (1-99). Default: 24.
.PARAMETER AdditionalKeyword
    Optional project words added to the built-in high-confidence keywords (for example a
    client's batch or project code). Combined with IPCleanup.AdditionalKeywords from
    -ProfilePath.
.PARAMETER ProfilePath
    Optional client profile (.psd1, profile format 1). Its IPCleanup.AdditionalKeywords list is
    added to the built-in high-confidence keywords.
.PARAMETER Credential
    Optional. Credential to use for remote sessions. If omitted, the
    current session's identity (already domain admin, per this workflow's
    prerequisites) is used via Kerberos/Negotiate -- no interactive prompt
    is ever triggered by this script.
.PARAMETER OutputPath
    Local folder (on the machine running the scan) where the consolidated candidates CSV,
    unreachable-hosts report, and scan log are written. Defaults to
    Documents\CleanupManifests in the current user's profile (created if missing).
.PARAMETER Version
    Prints the script version and exits. Alias: -v.
.EXAMPLE
    .\Invoke-PTCCIPCleanupScanRemote.ps1 -ServerInventoryCsv '.\servers_inventory.csv'
    Reads real FQDNs from the inventory file (recommended), scans locally
    if the running host happens to be one of them, and scans the rest
    remotely.
.EXAMPLE
    .\Invoke-PTCCIPCleanupScanRemote.ps1 -ServerInventoryCsv '.\servers_inventory.csv' -Verbose
    Same as above, with verbose per-file and per-server logging.
.EXAMPLE
    .\Invoke-PTCCIPCleanupScanRemote.ps1 -DomainSuffix 'corp.contoso.com' -FallbackServerCount 10
    Fallback mode: guesses SERVER01.corp.contoso.com through
    SERVER10.corp.contoso.com. Only use this if no inventory CSV is
    available -- verify at least one hostname resolves before trusting a
    full run to this pattern.
.EXAMPLE
    .\Invoke-PTCCIPCleanupScanRemote.ps1 -ServerInventoryCsv '.\servers_inventory.csv' -ProfilePath 'C:\Data\Contoso\ClientProfile.psd1'
    Adds the client's project words (IPCleanup.AdditionalKeywords) to the keyword list.
.EXAMPLE
    .\Invoke-PTCCIPCleanupScanRemote.ps1 -ServerInventoryCsv '.\servers_inventory.csv' -AdditionalExtensions '.json'
    Also matches .json files against the keyword list, in addition to the
    default .ps1/.py, across the local server and all remote targets. Use
    only when you know specific non-script files carry your own IP.
.EXAMPLE
    .\Invoke-PTCCIPCleanupScanRemote.ps1 -Version
    Prints the script version and exits without scanning anything.
.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 or PowerShell 7 (Windows; WinRM to the targets)

    Changelog
    2.0.0 (2026-12-09) Renamed from Invoke-IPCleanupScanRemote.ps1 (ProteconCorp, LLC naming) and made
                       client-neutral: client project words removed from the built-in keywords
                       (now -AdditionalKeyword or IPCleanup.AdditionalKeywords from -ProfilePath,
                       as in Invoke-PTCCIPCleanupScan 2.0.0); client host names removed from the
                       help. -DomainSuffix fallback no longer inserts a fixed 'ds.' label (pass the
                       full suffix) and its server count is -FallbackServerCount (default 24).
                       Output defaults to Documents\CleanupManifests in the user profile instead
                       of the script's folder (the Scripts repo). Bug fix: an inventory CSV without
                       the optional Label, Alias or Notes columns stopped the run under strict
                       mode; those columns are now read safely. Exit code 1 when any reachable
                       server could not be scanned. -v alias, messages on the information stream
                       instead of the output pipeline, CSV -NoTypeInformation only in Windows
                       PowerShell, labelled attribution block. CSV columns and the extension
                       safety check unchanged.
    1.2.0 (2026-08-08) -AdditionalExtensions for explicit opt-in to more extensions; the post-scan
                       safety check validates against the configured extension set.
    1.1.1              CRITICAL FIX: Get-ChildItem -Include with -LiteralPath -Recurse did not
                       filter by extension; replaced with an explicit Where-Object filter plus a
                       post-scan assertion. Candidates CSVs from 1.1.0 or earlier are unreliable.
    1.1.0              -ServerInventoryCsv (FQDN, Label, Alias, Notes, Skip) instead of a guessed
                       naming pattern; -DomainSuffix became a fallback.
    1.0.0              Initial version.

    Requires domain admin rights (or equivalent WinRM access) on all target
    servers. Confirmed by the requester as in place for this workflow.

    Idempotent: this script only reads. Re-running it produces a fresh
    snapshot each time; it never modifies state, so there is nothing to
    conflict with from a prior run.
#>

[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(ParameterSetName = 'Run')]
    [string[]]$ComputerName,

    [ValidateNotNullOrEmpty()]
    [string]$ServerInventoryCsv,

    [string[]]$AdditionalExtensions = @(),

    [ValidateNotNullOrEmpty()]
    [string]$DomainSuffix,

    [ValidateRange(1, 99)]
    [int]$FallbackServerCount = 24,

    [string[]]$AdditionalKeyword = @(),

    [string]$ProfilePath,

    [System.Management.Automation.PSCredential]$Credential,

    [ValidateNotNullOrEmpty()]
    [string]$OutputPath = (Join-Path -Path (Join-Path -Path ([Environment]::GetFolderPath('UserProfile')) -ChildPath 'Documents') -ChildPath 'CleanupManifests'),

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (-not $PSBoundParameters.ContainsKey('InformationAction')) { $InformationPreference = 'Continue' }

$ScriptName = 'Invoke-PTCCIPCleanupScanRemote'
$ScriptVersion = '2.0.0'

if ($Version) {
    Write-Output "$ScriptName $ScriptVersion"
    return
}

Write-Information -MessageData "$ScriptName.ps1 - Version $ScriptVersion"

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

function Get-PTCCRowValue {
    param([AllowNull()][object]$Row, [Parameter(Mandatory)][string]$Column)
    if ($null -eq $Row) { return $null }
    if ($Row.PSObject.Properties.Name -contains $Column) { return $Row.$Column }
    return $null
}

$clientProfile = $null
if ($ProfilePath) { $clientProfile = Import-PTCCClientProfile -Path $ProfilePath }

# ---------------------------------------------------------------------------
# Keyword and exclusion definitions (identical to the laptop workflow)
# ---------------------------------------------------------------------------

$HighConfidenceKeywords = [System.Collections.Generic.List[string]]::new()
foreach ($kw in @('Keraunos', 'T2T', 'sessions', 'session', 'ShareGate', 'Migration')) { $HighConfidenceKeywords.Add($kw) }
# Engagement-specific keywords: parameter plus client profile (IPCleanup.AdditionalKeywords).
foreach ($kw in @($AdditionalKeyword) + @(Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'IPCleanup.AdditionalKeywords' -Default @())) {
    $word = ([string]$kw).Trim()
    if ($word -and -not $HighConfidenceKeywords.Contains($word)) { $HighConfidenceKeywords.Add($word) }
}
$HighConfidenceKeywords = $HighConfidenceKeywords.ToArray()
Write-Information -MessageData "High-confidence keywords: $($HighConfidenceKeywords -join ', ')"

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

$TargetSubfolders = @('Documents', 'Desktop', 'Downloads')

$AllowedExtensions = @('.ps1', '.py') + @($AdditionalExtensions)
$csvParams = @{ Encoding = 'UTF8' }
if ($PSVersionTable.PSEdition -eq 'Desktop') { $csvParams['NoTypeInformation'] = $true }
if ($AdditionalExtensions.Count -gt 0) {
    Write-Information -MessageData "Extension scope widened by explicit opt-in. Matching: $($AllowedExtensions -join ', ')"
    Write-Information -MessageData ''
}

# ---------------------------------------------------------------------------
# Setup
# ---------------------------------------------------------------------------

$OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if (-not (Test-Path -LiteralPath $OutputPath)) {
    $null = New-Item -Path $OutputPath -ItemType Directory -Force
}

$timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$candidatesPath = Join-Path $OutputPath "IPCleanup-RemoteCandidates-$timestamp.csv"
$unreachablePath = Join-Path $OutputPath "IPCleanup-UnreachableHosts-$timestamp.csv"
$scanLogPath = Join-Path $OutputPath "IPCleanup-RemoteScanLog-$timestamp.txt"

function Write-ScanLog {
    param([string]$Message, [string]$Level = 'INFO')
    $line = "[{0}] [{1}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Add-Content -LiteralPath $scanLogPath -Value $line -Encoding UTF8
    switch ($Level) {
        'WARN' { Write-Warning -Message $Message }
        'ERROR' { Write-Warning -Message $Message }
        'SUCCESS' { Write-Information -MessageData $Message }
        default { Write-Verbose -Message $Message }
    }
}

$inventoryMeta = @{}
$skippedFromInventory = [System.Collections.Generic.List[object]]::new()

if (-not $ComputerName) {
    if ($ServerInventoryCsv) {
        if (-not (Test-Path -LiteralPath $ServerInventoryCsv)) {
            throw "ServerInventoryCsv not found: $ServerInventoryCsv"
        }

        Write-ScanLog "Reading server list from inventory CSV: $ServerInventoryCsv"
        $inventoryRows = @(Import-Csv -LiteralPath $ServerInventoryCsv)

        $resolvedNames = [System.Collections.Generic.List[string]]::new()

        foreach ($invRow in $inventoryRows) {
            $fqdn = $null
            if ($invRow.PSObject.Properties.Name -contains 'FQDN') {
                $fqdn = $invRow.FQDN
            }

            if ([string]::IsNullOrWhiteSpace($fqdn)) {
                Write-ScanLog "Inventory row missing FQDN value, skipping row: $($invRow | Out-String)" -Level 'WARN'
                continue
            }
            $fqdn = $fqdn.Trim()

            $skipValue = $null
            if ($invRow.PSObject.Properties.Name -contains 'Skip') {
                $skipValue = $invRow.Skip
            }

            if (-not [string]::IsNullOrWhiteSpace($skipValue)) {
                $skippedFromInventory.Add([PSCustomObject]@{
                    FQDN   = $fqdn
                    Label  = Get-PTCCRowValue -Row $invRow -Column 'Label'
                    Reason = $skipValue
                })
                Write-ScanLog "Inventory marks Skip for $fqdn (Label: $(Get-PTCCRowValue -Row $invRow -Column 'Label')) - reason: $skipValue"
                continue
            }

            $resolvedNames.Add($fqdn)
            $inventoryMeta[$fqdn] = [PSCustomObject]@{
                Label = Get-PTCCRowValue -Row $invRow -Column 'Label'
                Alias = Get-PTCCRowValue -Row $invRow -Column 'Alias'
                Notes = Get-PTCCRowValue -Row $invRow -Column 'Notes'
            }
        }

        $ComputerName = $resolvedNames.ToArray()

        if ($skippedFromInventory.Count -gt 0) {
            Write-Information -MessageData "Inventory: $($skippedFromInventory.Count) server(s) marked Skip and excluded:"
            foreach ($s in $skippedFromInventory) {
                Write-Information -MessageData "  - $($s.FQDN) ($($s.Label)): $($s.Reason)"
            }
            Write-Information -MessageData ''
        }
    }
    elseif ($DomainSuffix) {
        Write-ScanLog 'No -ComputerName or -ServerInventoryCsv supplied; falling back to guessed SERVERnn naming pattern. This is a guess, not verified against real hostnames.' -Level 'WARN'
        $ComputerName = 1..$FallbackServerCount | ForEach-Object -Process {
            $num = $_.ToString('00')
            "SERVER$num.$($DomainSuffix.TrimStart('.'))"
        }
    }
    else {
        throw 'Supply one of: -ComputerName, -ServerInventoryCsv (recommended), or -DomainSuffix.'
    }
}

$localNames = @(
    'localhost',
    '127.0.0.1',
    '.',
    $env:COMPUTERNAME
)

$localTarget = $null
$remoteTargets = [System.Collections.Generic.List[string]]::new()

foreach ($target in $ComputerName) {
    $shortName = ($target -split '\.')[0]
    if (($localNames -contains $target) -or ($localNames -contains $shortName)) {
        $localTarget = $target
    }
    else {
        $remoteTargets.Add($target)
    }
}

Write-ScanLog "Local target detected: $(if ($localTarget) { $localTarget } else { '(none of the supplied names matched this machine)' })"
Write-ScanLog "Remote targets: $($remoteTargets.Count)"

# ---------------------------------------------------------------------------
# Pre-flight validation (before any scan attempt)
# ---------------------------------------------------------------------------

Write-Information -MessageData ''
Write-Information -MessageData "Pre-flight validation for $($remoteTargets.Count) remote target(s)..."

$reachable = [System.Collections.Generic.List[string]]::new()
$unreachable = [System.Collections.Generic.List[object]]::new()

$preflightTotal = $remoteTargets.Count
$preflightIndex = 0

foreach ($target in $remoteTargets) {
    $preflightIndex++
    if ($preflightTotal -gt 20) {
        Write-Progress -Activity 'Pre-flight validation' -Status $target -PercentComplete (($preflightIndex / $preflightTotal) * 100)
    }

    $dnsOk = $false
    $wsmanOk = $false
    $detail = ''

    try {
        $null = [System.Net.Dns]::GetHostEntry($target)
        $dnsOk = $true
    }
    catch {
        $detail = "DNS resolution failed: $($_.Exception.Message)"
    }

    if ($dnsOk) {
        try {
            $null = Test-WSMan -ComputerName $target -ErrorAction Stop
            $wsmanOk = $true
        }
        catch {
            $detail = "WinRM (Test-WSMan) failed: $($_.Exception.Message)"
        }
    }

    if ($dnsOk -and $wsmanOk) {
        $reachable.Add($target)
        Write-ScanLog "Pre-flight OK: $target"
    }
    else {
        $unreachable.Add([PSCustomObject]@{
            ComputerName = $target
            DnsResolved  = $dnsOk
            WinRmOk      = $wsmanOk
            Detail       = $detail
        })
        Write-ScanLog "Pre-flight FAILED: $target - $detail" -Level 'WARN'
    }
}

if ($preflightTotal -gt 20) {
    Write-Progress -Activity 'Pre-flight validation' -Completed
}

$unreachable | Export-Csv -LiteralPath $unreachablePath @csvParams

Write-Information -MessageData "Reachable   : $($reachable.Count) of $($remoteTargets.Count)"
Write-Information -MessageData "Unreachable : $($unreachable.Count) (see $unreachablePath)"
if ($unreachable.Count -gt 0) {
    Write-Information -MessageData ''
    Write-Information -MessageData 'Unreachable hosts (check for malformed FQDNs, e.g. missing a dot):'
    foreach ($u in $unreachable) {
        Write-Information -MessageData "  - $($u.ComputerName): $($u.Detail)"
    }
}
Write-Information -MessageData ''

# ---------------------------------------------------------------------------
# Scan logic (shared local/remote script block)
# ---------------------------------------------------------------------------

$scanScriptBlock = {
    param($HighKw, $LowKw, $ExcludedFragments, $Subfolders, $AllowedExts)

    $RootUserProfile = $env:USERPROFILE
    # Lists are passed in explicitly so the nested helpers do not depend on scope lookup.
    function Test-ExcludedPathLocal {
        param([string]$Path, [string[]]$Fragments)
        foreach ($fragment in $Fragments) {
            if ($Path -like "*$fragment*") { return $true }
        }
        return $false
    }

    function Get-MatchedKeywordLocal {
        param([string]$FileName, [string[]]$High, [string[]]$Low)
        foreach ($kw in $High) {
            if ($FileName -like "*$kw*") {
                return [PSCustomObject]@{ Keyword = $kw; Confidence = 'High' }
            }
        }
        foreach ($kw in $Low) {
            if ($FileName -like "*$kw*") {
                return [PSCustomObject]@{ Keyword = $kw; Confidence = 'Low' }
            }
        }
        return $null
    }

    $found = [System.Collections.Generic.List[object]]::new()

    foreach ($sub in $Subfolders) {
        $root = Join-Path $RootUserProfile $sub
        if (-not (Test-Path -LiteralPath $root)) { continue }

        $files = @(Get-ChildItem -LiteralPath $root -Recurse -File -ErrorAction SilentlyContinue | Where-Object { $AllowedExts -contains $_.Extension })

        foreach ($file in $files) {
            if (Test-ExcludedPathLocal -Path $file.FullName -Fragments $ExcludedFragments) { continue }

            $match = Get-MatchedKeywordLocal -FileName $file.Name -High $HighKw -Low $LowKw
            if ($null -ne $match) {
                $found.Add([PSCustomObject]@{
                    FullName      = $file.FullName
                    FileName      = $file.Name
                    Extension     = $file.Extension
                    Keyword       = $match.Keyword
                    Confidence    = $match.Confidence
                    SizeBytes     = $file.Length
                    LastWriteTime = $file.LastWriteTimeUtc.ToString('yyyy-MM-dd HH:mm:ss')
                    Approved      = ''
                })
            }
        }
    }

    return $found
}

# ---------------------------------------------------------------------------
# Local scan (this machine)
# ---------------------------------------------------------------------------

$allResults = [System.Collections.Generic.List[object]]::new()

if ($localTarget) {
    Write-Information -MessageData "Scanning local server ($localTarget)..."
    Write-ScanLog "Starting local scan on $localTarget"

    try {
        $localMatches = & $scanScriptBlock $HighConfidenceKeywords $LowConfidenceKeywords $ExcludedPathFragments $TargetSubfolders $AllowedExtensions
        $localMeta = $inventoryMeta[$localTarget]
        foreach ($m in $localMatches) {
            $m | Add-Member -MemberType NoteProperty -Name 'ComputerName' -Value $localTarget -Force
            $m | Add-Member -MemberType NoteProperty -Name 'Label' -Value $(if ($localMeta) { $localMeta.Label } else { '' }) -Force
            $m | Add-Member -MemberType NoteProperty -Name 'Alias' -Value $(if ($localMeta) { $localMeta.Alias } else { '' }) -Force
            $allResults.Add($m)
        }
        Write-ScanLog "Local scan complete on $localTarget - $($localMatches.Count) match(es)" -Level 'SUCCESS'
    }
    catch {
        Write-ScanLog "Local scan failed on $localTarget : $($_.Exception.Message)" -Level 'ERROR'
    }
}
else {
    Write-ScanLog 'No local target identified; skipping local scan.' -Level 'WARN'
}

# ---------------------------------------------------------------------------
# Remote scan (fan out to reachable servers)
# ---------------------------------------------------------------------------

$remoteScanErrors = [System.Collections.Generic.List[object]]::new()
$remoteTotal = $reachable.Count
$remoteIndex = 0

foreach ($target in $reachable) {
    $remoteIndex++
    Write-Progress -Activity 'Scanning remote servers' -Status $target -PercentComplete (($remoteIndex / $remoteTotal) * 100)

    $session = $null
    try {
        $sessionParams = @{
            ComputerName   = $target
            Authentication = 'Negotiate'
            ErrorAction    = 'Stop'
        }
        if ($Credential) {
            $sessionParams['Credential'] = $Credential
        }

        $session = New-PSSession @sessionParams

        Write-ScanLog "Connected to $target, scanning..."

        $remoteMatches = Invoke-Command -Session $session -ScriptBlock $scanScriptBlock -ArgumentList @(
            $HighConfidenceKeywords,
            $LowConfidenceKeywords,
            $ExcludedPathFragments,
            $TargetSubfolders,
            $AllowedExtensions
        )

        $remoteMeta = $inventoryMeta[$target]
        foreach ($m in $remoteMatches) {
            $m | Add-Member -MemberType NoteProperty -Name 'ComputerName' -Value $target -Force
            $m | Add-Member -MemberType NoteProperty -Name 'Label' -Value $(if ($remoteMeta) { $remoteMeta.Label } else { '' }) -Force
            $m | Add-Member -MemberType NoteProperty -Name 'Alias' -Value $(if ($remoteMeta) { $remoteMeta.Alias } else { '' }) -Force
            $allResults.Add($m)
        }

        Write-ScanLog "Scan complete on $target - $(@($remoteMatches).Count) match(es)" -Level 'SUCCESS'
    }
    catch {
        $remoteScanErrors.Add([PSCustomObject]@{
            ComputerName = $target
            Detail       = $_.Exception.Message
        })
        Write-ScanLog "Scan failed on $target : $($_.Exception.Message)" -Level 'ERROR'
    }
    finally {
        if ($session) {
            Remove-PSSession -Session $session -ErrorAction SilentlyContinue
        }
    }
}

Write-Progress -Activity 'Scanning remote servers' -Completed

# ---------------------------------------------------------------------------
# Consolidate and write output
# ---------------------------------------------------------------------------

$badExtensions = @($allResults | Where-Object { $AllowedExtensions -notcontains $_.Extension })
if ($badExtensions.Count -gt 0) {
    Write-ScanLog "SAFETY CHECK FAILED: $($badExtensions.Count) result(s) have an extension outside the configured set ($($AllowedExtensions -join ', ')). Aborting before writing candidates CSV." -Level 'ERROR'
    foreach ($b in $badExtensions) {
        Write-ScanLog "  Unexpected extension '$($b.Extension)' on $($b.ComputerName): $($b.FullName)" -Level 'ERROR'
    }
    throw "Safety check failed: $($badExtensions.Count) file(s) outside the configured extension set matched the scan filter. No CSV was written. See scan log: $scanLogPath"
}

$allResults | Sort-Object -Property ComputerName, Confidence, FileName | Export-Csv -LiteralPath $candidatesPath @csvParams

$highCount = @($allResults | Where-Object { $_.Confidence -eq 'High' }).Count
$lowCount = @($allResults | Where-Object { $_.Confidence -eq 'Low' }).Count
$serversScanned = @($allResults | ForEach-Object -Process { $_.ComputerName } | Sort-Object -Unique).Count

Write-Information -MessageData ''
Write-Information -MessageData '==================== SCAN SUMMARY ===================='
Write-Information -MessageData "Local server scanned    : $(if ($localTarget) { 1 } else { 0 })"
Write-Information -MessageData "Remote servers reachable: $($reachable.Count)"
Write-Information -MessageData "Remote servers unreachable: $($unreachable.Count)"
Write-Information -MessageData "Remote scan errors       : $($remoteScanErrors.Count)"
Write-Information -MessageData "Servers with candidates  : $serversScanned"
Write-Information -MessageData "Total candidates found   : $($allResults.Count)"
Write-Information -MessageData "  High confidence        : $highCount"
Write-Information -MessageData "  Low confidence         : $lowCount  (SG / build -- review individually)"
Write-Information -MessageData "Candidates CSV           : $candidatesPath"
Write-Information -MessageData "Unreachable hosts CSV    : $unreachablePath"
Write-Information -MessageData "Scan log                 : $scanLogPath"
Write-Information -MessageData '========================================================'

if ($remoteScanErrors.Count -gt 0) {
    Write-Information -MessageData ''
    Write-Information -MessageData 'Servers reachable at pre-flight but the scan itself failed:'
    foreach ($e in $remoteScanErrors) {
        Write-Information -MessageData "  - $($e.ComputerName): $($e.Detail)"
    }
}

Write-Information -MessageData ''
Write-Information -MessageData 'NEXT STEP: Review the candidates CSV exactly as with the laptop workflow (Invoke-PTCCIPCleanupScan).'
Write-Information -MessageData 'Set Approved = Y per row. There is no remote execute/delete script yet --'
Write-Information -MessageData 'that would need its own explicit build and approval step.'
Write-Information -MessageData ''
Write-Information -MessageData "$ScriptName v$ScriptVersion complete."

if ($remoteScanErrors.Count -gt 0) { exit 1 }
exit 0

# End of Script