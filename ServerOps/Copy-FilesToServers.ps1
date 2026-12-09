#Requires -Version 5.1

<#
============================== VERSION HISTORY ==============================
v1.0.0 Generalized out of an earlier migration project's scripts
    (Copy-MigrationFilesToServers.ps1, Copy-FinalDeltaBatchToServers.ps1, and
    related Copy-*ToServers.ps1 siblings). Kept what those proved out under
    real conditions:
      - WinRM PSSession + Copy-Item -ToSession as the transport. NOT admin-
        share UNC copies (\\server\C$\...) -- the oldest sibling script
        (Copy-MigrationZIPs.ps1) used robocopy over C$, but every later
        script in that project abandoned it with the same note: SMB/445
        admin-share copies were blocked between those servers while WinRM
        remained open. Defaulting to WinRM here on the same reasoning --
        it's the transport that was actually proven to work in this class
        of locked-down migration-server environment, not admin-share copies.
      - Local-target detection to avoid the double-hop/loopback auth failure
        that happens when a server tries to WinRM into itself.
      - Manifest CSV + timestamped log, skip-vs-overwrite semantics.
    What's different/new, generalizing beyond the earlier project-specific version:
      - No hardcoded project name, account name, or file list anywhere.
        -SourceFiles and -ServerInventory are the only required inputs.
      - The earlier scripts assumed exactly ONE service account per server. This
        project's reality is different: multiple service accounts can be
        logged into and own separate profiles on the SAME physical server
        (confirmed live: svc15 and svc05 both have their own
        profile on the same box, SERVER01). Redesigned the inventory
        model around that: one row per (Account, Server) DEPLOYMENT TARGET,
        not one row per server -- however many accounts share a box, each
        just gets its own row. -IncludeAccounts/-ExcludeAccounts (wildcard-
        capable) filter which rows a given run touches, so "only my bundle
        of accounts" is a run-time filter over generic data, not a hardcoded
        two-way split baked into the script.
      - Because deployment now targets a SPECIFIC account's own profile
        (not a single shared service-account profile the whole team already
        knows the password to), the script needs to authenticate AS that
        specific account for every non-local target. Added per-account
        encrypted credential caching (Export-Clixml/Import-Clixml, Windows
        DPAPI, same proven pattern as Add-SitesToShareGate.ps1's
        Get-CachedCredential) -- prompts once per account, reuses silently
        after that, across runs, until the cache file is deleted (e.g.
        after a password rotation).
      - "Local" now means "the CURRENT machine AND the CURRENTLY LOGGED-IN
        ACCOUNT" specifically, not just "the current machine" -- a
        same-machine, different-account target (e.g. deploying into svc05's
        profile while logged in as svc15 on that same box) still opens an
        explicit PSSession authenticated as that other account, rather than
        assuming the current session has NTFS permission to write directly
        into a different account's profile. This is a single hop (this
        machine's WinRM client to that machine's WinRM service, using an
        explicitly supplied alternate credential) -- not the double-hop
        pattern (a remote session trying to authenticate OUT to a THIRD
        system using passed-through credentials), so it does not hit the
        double-hop/CredSSP problem the local-target special-case exists to
        avoid in the first place.
      - Added SHA-256 hash verification after every copy (local file vs.
        remote file, remote computed via Invoke-Command) -- the earlier project's
        siblings trusted Copy-Item's own success/exception for correctness;
        this adds an explicit, logged proof the bytes that landed match the
        source, not just that the cmdlet didn't throw.
      - Added a Test-WSMan preflight per target server before attempting a
        PSSession, so an unreachable server (VPN not covering it, WinRM not
        listening, firewalled) is reported cleanly per-row rather than
        surfacing as a generic connection-exception deep in the copy logic.
      - Inventory column names are auto-detected from a configurable
        candidate list (same pattern as this project's other tools), so a
        differently-labeled inventory file (FQDN/Label vs SERVERS/
        SERVICE_ACCOUNTS, etc.) works without a script change.
v1.0.1 A live -WhatIf run confirmed the WinRM reachability check never ran
    at all under -WhatIf, since it sat inside the ShouldProcess-gated block
    alongside the credential prompt and actual copy -- every remote target
    showed an identical "would copy" line with no way to tell which of the
    9 remote servers were even reachable before committing to a real run.
    Moved the Test-WSMan check ahead of the ShouldProcess gate: it is
    read-only and never touches credentials, so (same principle as
    Add-SitesToShareGate.ps1's transcript/log fix) it now runs even under
    -WhatIf, while the credential prompt and actual PSSession/copy stay
    gated behind ShouldProcess as before. An unreachable server is now
    flagged during a dry run, not just discovered during the real one.
    Also fixed a cosmetic double-space in the per-target header line when
    the "(this session)" suffix was empty.
v1.0.2 A live -WhatIf run surfaced the actual scale of a bug the 1.0.1
    entry above didn't catch: Write-Status's Add-Content call was never
    protected against -WhatIf at all, and Add-Content itself supports
    ShouldProcess -- so under global $WhatIfPreference, EVERY single log
    line triggered PowerShell's own "What if: Performing the operation
    'Add Content'..." message (drowning out the actual status lines) AND
    silently wrote nothing to the log file, the worst of both outcomes at
    once. Fixed with the same local $WhatIfPreference neutralization
    pattern already used in Add-SitesToShareGate.ps1's Write-Log -- this
    script's own logging should have gotten that same treatment the first
    time, not been reintroduced as a fresh bug.
v1.0.3 A live run's output was reported landing in
    C:\Users\<account>\ (the account's home directory root) instead of
    anywhere near Documents\Migration. Root cause: -OutputRoot defaulted
    to '.', which resolves against the CALLER's working directory at
    invocation time -- not this script's own location -- and the caller
    happened to be sitting in their home folder when running the script by
    full path (PowerShell does not cd into a script's folder just because
    it was invoked from there). Changed the default to a "Logs" subfolder
    next to this script itself ($PSScriptRoot\Logs), computed after
    param() rather than as a static default, so output location no longer
    depends on the caller's working directory at all.
v1.0.4 A live full (non-WhatIf) run against all 10 targets copied and
    hash-verified successfully on 9 of them, but failed BOTH files on the
    10th -- the current session's own target (svc15 on
    SERVER01), which turned out to be the actual source-of-truth
    location for these files. Copy-Item correctly refuses to copy a file
    onto itself ("Cannot overwrite the item ... with itself"), which this
    script's local-copy path was treating as a failure rather than
    recognizing as already-up-to-date. Fixed: for a local target, resolve
    both the source and destination paths first and, if they're the exact
    same file, report 'Already up to date (source is the destination)'
    (counted as success, hash trivially verified) instead of attempting
    and failing a self-copy. Updated the OK/FAIL classification in both
    the per-line status and the final summary counts to recognize this
    new status alongside 'Copied*'.
v1.0.5 A live run under PowerShell 7.7 printed "WARNING: Parameter
    'NoTypeInformation' is obsolete" when the manifest CSV was written.
    -NoTypeInformation is the default since PowerShell 6 and the switch is
    obsolete there, but Windows PowerShell 5.1 still writes a #TYPE line
    without it. The manifest Export-Csv now passes -NoTypeInformation only
    when running on PowerShell 5.x, so both shells write the same CSV with
    no warning. No other behaviour change.
v1.0.6 PSScriptAnalyzer 1.23.0 reported 14 findings, all carried over
    from earlier versions and none a defect; each is now suppressed with a
    written justification at script level (no code change):
      - PSReviewUnusedParameter (AccountColumnNames, ServerColumnNames,
        DomainColumnNames): used inside the inventory reader function,
        which the rule cannot see.
      - PSUseUsingScopeModifierInNewRunspaces: every Invoke-Command block
        receives its values through param() and -ArgumentList.
      - PSAvoidUsingPlainTextForPassword (CredentialCachePath): a folder
        path for the DPAPI credential cache, not a password.
      - PSAvoidUsingWriteHost: Write-Status colours console lines on
        purpose and also writes every line to the log file.
    Added the .NOTES block (version, author, contact, copyright, licence).
    The first example now uses the inventory file actually deployed
    (Servers.xlsx); the old name had
    been copied into live commands twice and stopped the run at its
    input check.
v1.0.7 The 1.0.6 desktop analyzer run still reported 1 finding:
    PSReviewUnusedParameter on DefaultDomain, the fourth parameter the
    1.0.5 run flagged (lines 282-288 covered four parameters, not three).
    It is used by the inventory reader function (fallback domain when the
    inventory has no domain value), so it gets the same justified
    suppression. The 1.0.6 commit message said 0 findings; the real
    count for 1.0.6 was 1. No code change.
v1.0.8 Client-neutral help and history: real server, account and file
    names replaced with SERVER01, svcNN, Servers.xlsx and
    Migration_Plan.xlsx; attribution block in the standard layout. No code
    change. History with the real names is kept in the client project
    folder.
===============================================================================
#>

<#
.SYNOPSIS
    Copies one or more local files out to every (or a filtered subset of)
    service-account profile(s) listed in a server/account inventory, over
    WinRM, replacing whatever is already there by default.

.DESCRIPTION
    Point this at any inventory file with one row per (account, server)
    deployment target -- however many accounts share a physical server, each
    just needs its own row -- and a list of local files to distribute, and it
    copies every file to <DestFolderRelativeToProfile> under EACH target
    account's own Windows profile on its server:
        \\<server>\C$\Users\<account>\<DestFolderRelativeToProfile>\<filename>
    (reached via an authenticated WinRM session, not a raw UNC path -- see
    TRANSPORT below.)

    IDENTITY FILTERING
    -IncludeAccounts / -ExcludeAccounts accept wildcard patterns and filter
    which inventory rows this run touches. This is how "only deploy to my
    own bundle of accounts" works -- it is a run-time filter over ordinary
    inventory data, there is no concept of named account "sets" baked into
    the script itself. Examples:
        -IncludeAccounts '*svc1[5-9]', '*svc2[0-4]'   # accounts 15-24 only
        -ExcludeAccounts '*svc05'                       # everything except svc05

    TRANSPORT
    WinRM PSSession + Copy-Item -ToSession for every target. A target is
    treated as "local" (plain Copy-Item, no session) ONLY when its Server
    matches this machine's hostname AND its Account matches the currently
    logged-in account -- i.e. the one row that represents this exact running
    session. Every OTHER target -- including a different account on this
    SAME physical machine -- opens an explicit PSSession authenticated as
    that target's own account. See the version history above for why that
    does not trigger the double-hop problem the local-session special case
    exists to avoid.

    CREDENTIALS
    Each target account's password is prompted for once and cached
    encrypted (Windows DPAPI via Export-Clixml, tied to the Windows user +
    machine that created it) under -CredentialCachePath, keyed by account
    name. Every later run against that account, from that same login on
    that same machine, is unattended. Delete that account's cache file to
    force a re-prompt (e.g. after a password rotation).

    VERIFICATION
    Unless -SkipHashVerification is used, every copy is followed by a
    SHA-256 comparison of the source file against the file that actually
    landed at the destination (computed remotely via Invoke-Command for a
    non-local target). A copy that "succeeded" per Copy-Item but produced a
    hash mismatch is logged and reported as a failure, not a success --
    Copy-Item not throwing proves it didn't error, not that the bytes match.

    OUTPUT
    A timestamped manifest CSV (Account, Server, SourceFile, Destination,
    Status, HashVerified, Notes) plus a console/log summary, written to
    -OutputRoot.

.PARAMETER SourceFiles
    One or more local file paths to distribute. Each is copied to the same
    relative destination folder on every target.

.PARAMETER ServerInventory
    Path to the inventory (.xlsx or .csv). One row per (account, server)
    deployment target. Column names are auto-detected (see the *ColumnNames
    parameters below); pass explicit names if your file uses something not
    already in those candidate lists.

.PARAMETER DestFolderRelativeToProfile
    Folder under each target account's OWN profile to copy files into.
    Default: 'Documents\Migration'.

.PARAMETER IncludeAccounts
    Optional wildcard pattern(s). Only inventory rows whose Account matches
    at least one pattern are processed. Default: all rows (subject to
    -ExcludeAccounts and any Skip column).

.PARAMETER ExcludeAccounts
    Optional wildcard pattern(s). Inventory rows whose Account matches any
    pattern are excluded, applied AFTER -IncludeAccounts.

.PARAMETER AccountColumnNames
    Candidate header names (case-insensitive) checked to find the account
    column. Default covers common variants including this project's
    'SERVICE_ACCOUNTS'.

.PARAMETER ServerColumnNames
    Candidate header names for the server/hostname column. Default covers
    common variants including this project's 'SERVERS'.

.PARAMETER DomainColumnNames
    Candidate header names for a per-row domain column. If no matching
    column exists (or a row's value is blank), -DefaultDomain is used.

.PARAMETER DefaultDomain
    Domain to qualify an account with with when the inventory has no
    domain column or a row's domain is blank, e.g. 'domain\account' for the
    credential prompt and WinRM authentication.

.PARAMETER CredentialCachePath
    Folder for the per-account encrypted credential cache. Default:
    "$HOME\Documents\Migration\ServiceAccountCredentials".

.PARAMETER SkipExisting
    If supplied, a destination file that already exists is left alone
    instead of being overwritten. Default (no switch): always overwrite --
    matches "replace what's there with the updated version."

.PARAMETER SkipHashVerification
    Skip the post-copy SHA-256 verification. Off by default; only disable
    this for a quick/low-stakes run where the extra round-trip isn't worth
    it.

.PARAMETER OutputRoot
    Local folder for the log and manifest CSV. Default: a "Logs" subfolder
    next to this script itself (not the caller's current directory --
    that resolved unpredictably depending on where the script happened to
    be invoked from).

.EXAMPLE
    # Deploy the updated script + workbook to your own svc15-svc24 bundle only
    .\Copy-FilesToServers.ps1 `
        -SourceFiles 'C:\Users\svc15\Documents\Migration\Add-SitesToShareGate.ps1', `
                      'C:\Users\svc15\Documents\Migration\Migration_Plan.xlsx' `
        -ServerInventory 'C:\Users\svc15\Documents\Migration\Servers.xlsx' `
        -IncludeAccounts '*svc1[5-9]', '*svc2[0-4]' `
        -DefaultDomain 'TDY'

.EXAMPLE
    # Both bundles on every server
    .\Copy-FilesToServers.ps1 -SourceFiles .\Add-SitesToShareGate.ps1,.\Master.xlsx `
        -ServerInventory .\Servers.xlsx -DefaultDomain 'TDY'

.EXAMPLE
    # Dry run first
    .\Copy-FilesToServers.ps1 -SourceFiles .\Add-SitesToShareGate.ps1 `
        -ServerInventory .\Servers.xlsx -IncludeAccounts '*svc1[5-9]','*svc2[0-4]' -WhatIf

.NOTES
    Version : 1.0.8
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written authorization from ProteconCorp, LLC.
#>

[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'AccountColumnNames', Justification = 'Used by the inventory reader function through script scope.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'ServerColumnNames', Justification = 'Used by the inventory reader function through script scope.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'DomainColumnNames', Justification = 'Used by the inventory reader function through script scope.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'DefaultDomain', Justification = 'Used by the inventory reader function through script scope as the fallback domain.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseUsingScopeModifierInNewRunspaces', '', Justification = 'Every Invoke-Command script block takes its values through param() and -ArgumentList.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingPlainTextForPassword', 'CredentialCachePath', Justification = 'Folder path of the DPAPI-encrypted credential cache, not a password.')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Write-Status colours operator console lines and also writes each line to the log file.')]
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ foreach ($f in $_) { if (-not (Test-Path -LiteralPath $f -PathType Leaf)) { throw "Source file not found: $f" } }; $true })]
    [string[]]$SourceFiles,

    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ServerInventory,

    [string]$DestFolderRelativeToProfile = 'Documents\Migration',

    [string[]]$IncludeAccounts = @(),

    [string[]]$ExcludeAccounts = @(),

    [string[]]$AccountColumnNames = @('SERVICE_ACCOUNTS', 'Account', 'ServiceAccount', 'Identity', 'User'),

    [string[]]$ServerColumnNames = @('SERVERS', 'Server', 'FQDN', 'Hostname', 'ComputerName'),

    [string[]]$DomainColumnNames = @('DOMAIN', 'Domain'),

    [string]$DefaultDomain = '',

    [string]$CredentialCachePath = (Join-Path $HOME 'Documents\Migration\ServiceAccountCredentials'),

    [switch]$SkipExisting,

    [switch]$SkipHashVerification,

    [string]$OutputRoot
)

if (-not $OutputRoot) {
    # Deliberately NOT defaulting to '.' -- that resolves against whatever
    # the CALLER's working directory happened to be at invocation time, not
    # this script's own location, which is exactly what made a real run's
    # log/manifest land in the user's home directory root instead of
    # anywhere near Documents\Migration. Default to a Logs folder next to
    # this script itself when that's resolvable ($PSScriptRoot, reliably
    # populated for a script invoked directly or by path), falling back to
    # the same Documents\Migration\Logs convention Add-SitesToShareGate.ps1
    # already uses if not (e.g. run via dot-sourcing).
    $OutputRoot = if ($PSScriptRoot) { Join-Path $PSScriptRoot 'Logs' } else { Join-Path $HOME 'Documents\Migration\Logs' }
}

$ScriptVersion = '1.0.8'
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'

function Write-Status {
    param([string]$Level, [string]$Message)
    $color = switch ($Level) {
        'OK'   { 'Green' }
        'WARN' { 'Yellow' }
        'FAIL' { 'Red' }
        'SKIP' { 'DarkGray' }
        default { 'Cyan' }
    }
    $line = "[{0}] [{1}] {2}" -f (Get-Date -Format 'HH:mm:ss'), $Level, $Message
    Write-Host $line -ForegroundColor $color
    if ($script:LogFile) {
        # Writing the local diagnostic log is not a mutation of the target
        # servers, so it shouldn't be suppressed under -WhatIf -- and since
        # Add-Content itself supports ShouldProcess, leaving it unprotected
        # means every single log line triggers PowerShell's own "What if:
        # Performing the operation 'Add Content'..." message AND never
        # actually writes anything, which is worse than either outcome on
        # its own. Same fix, same reasoning, as Add-SitesToShareGate.ps1's
        # Write-Log: locally neutralize $WhatIfPreference around just this
        # call.
        $savedWhatIfPreference = $WhatIfPreference
        $WhatIfPreference = $false
        try {
            Add-Content -LiteralPath $script:LogFile -Value $line -Encoding UTF8 -ErrorAction Stop
        }
        catch {
            Write-Warning "Unable to append log '$($script:LogFile)': $($_.Exception.Message)"
        }
        finally {
            $WhatIfPreference = $savedWhatIfPreference
        }
    }
}

function Find-ColumnName {
    param($Row, [string[]]$Candidates)
    foreach ($candidate in $Candidates) {
        $prop = $Row.PSObject.Properties | Where-Object { $_.Name.Trim().ToLowerInvariant() -eq $candidate.Trim().ToLowerInvariant() } | Select-Object -First 1
        if ($prop) { return $prop.Name }
    }
    return $null
}

function Import-AccountServerInventory {
    param([string]$Path)

    if (-not (Get-Module -ListAvailable -Name ImportExcel) -and $Path -match '\.xlsx$') {
        throw "ImportExcel module not found (required to read .xlsx inventories). Install with: Install-Module ImportExcel -Scope CurrentUser"
    }

    $rows = if ($Path -match '\.xlsx$') {
        Import-Module -Name ImportExcel -ErrorAction Stop
        @(Import-Excel -Path $Path)
    }
    else {
        @(Import-Csv -Path $Path)
    }

    if ($rows.Count -eq 0) { return @() }

    $acctCol = Find-ColumnName -Row $rows[0] -Candidates $AccountColumnNames
    $srvCol = Find-ColumnName -Row $rows[0] -Candidates $ServerColumnNames
    $domCol = Find-ColumnName -Row $rows[0] -Candidates $DomainColumnNames

    if (-not $acctCol -or -not $srvCol) {
        throw "Could not detect both an Account and a Server column in '$Path' (Account match: $(if ($acctCol) { $acctCol } else { 'none' }); Server match: $(if ($srvCol) { $srvCol } else { 'none' })). Pass -AccountColumnNames/-ServerColumnNames to extend the candidate list."
    }
    Write-Status 'INFO' "Inventory columns detected: Account='$acctCol', Server='$srvCol', Domain='$(if ($domCol) { $domCol } else { "(none -- using -DefaultDomain)" })'"

    $result = [System.Collections.Generic.List[object]]::new()
    foreach ($r in $rows) {
        $acct = [string]($r.$acctCol)
        $srv = if ($srvCol) { [string]($r.$srvCol) } else { $null }
        $dom = if ($domCol) { [string]($r.$domCol) } else { $null }
        $acct = $acct.Trim()
        $srv = if ($srv) { $srv.Trim() } else { $null }
        $dom = if ([string]::IsNullOrWhiteSpace($dom)) { $DefaultDomain } else { $dom.Trim() }
        $skipVal = Find-ColumnName -Row $r -Candidates @('Skip')
        $skip = $false
        if ($skipVal) { $skip = [string]($r.$skipVal) -match '^(Y|Yes|1|True)$' }

        if (-not $acct -or -not $srv) { continue }   # incomplete row (e.g. server not yet filled in) -- silently excluded, not an error
        if ($skip) { continue }

        $result.Add([PSCustomObject]@{ Account = $acct; Server = $srv; Domain = $dom })
    }
    return $result
}

function Test-AccountFilterMatch {
    param([string]$Account, [string[]]$IncludePatterns, [string[]]$ExcludePatterns)
    $included = if (-not $IncludePatterns -or $IncludePatterns.Count -eq 0) {
        $true
    }
    else {
        [bool]($IncludePatterns | Where-Object { $Account -like $_ } | Select-Object -First 1)
    }
    if (-not $included) { return $false }
    if ($ExcludePatterns -and $ExcludePatterns.Count -gt 0) {
        $excluded = [bool]($ExcludePatterns | Where-Object { $Account -like $_ } | Select-Object -First 1)
        if ($excluded) { return $false }
    }
    return $true
}

function Get-CachedCredential {
    <#
        Returns a PSCredential for $Account (a full "domain\user" string),
        with $Account pre-filled as the username so only the password needs
        typing. First run for an account prompts and caches (DPAPI-encrypted,
        current Windows user + machine only); every run after that is silent.
        Delete the account's .xml under -CredentialCachePath to force a
        re-prompt (e.g. after a password rotation). Same pattern as
        Add-SitesToShareGate.ps1's Get-CachedCredential, reused here for
        consistency across this project's tooling.
    #>
    param([Parameter(Mandatory)][string]$Account)

    $safeName = ($Account -replace '[\\/:*?"<>|@]', '_')
    $credFile = Join-Path $CredentialCachePath "$safeName.xml"

    if (Test-Path -LiteralPath $credFile) {
        try {
            return Import-Clixml -LiteralPath $credFile -ErrorAction Stop
        }
        catch {
            Write-Status 'WARN' "Cached credential for $Account was unreadable ($($_.Exception.Message)) -- re-prompting."
        }
    }

    $cred = Get-Credential -UserName $Account -Message "Password for $Account (cached encrypted to $credFile for future unattended runs)"
    $cred | Export-Clixml -LiteralPath $credFile
    return $cred
}

function Get-RemoteOrLocalFileHash {
    param(
        [string]$Path,
        [System.Management.Automation.Runspaces.PSSession]$Session,
        [switch]$IsLocal
    )
    try {
        if ($IsLocal) {
            return (Get-FileHash -LiteralPath $Path -Algorithm SHA256 -ErrorAction Stop).Hash
        }
        return Invoke-Command -Session $Session -ScriptBlock {
            param($p)
            if (-not (Test-Path -LiteralPath $p)) { return $null }
            (Get-FileHash -LiteralPath $p -Algorithm SHA256 -ErrorAction Stop).Hash
        } -ArgumentList $Path
    }
    catch {
        return $null
    }
}

function Copy-FileToTarget {
    <#
        Copies one local file to one destination path on a target, either
        locally (IsLocal, plain Copy-Item, no session) or through an
        already-open PSSession. Overwrites by default; pass -SkipIfExists to
        leave an existing destination file alone instead. Returns a
        PSCustomObject: Status, HashVerified.
    #>
    param(
        [string]$LocalPath,
        [string]$RemotePath,
        [System.Management.Automation.Runspaces.PSSession]$Session,
        [switch]$IsLocal,
        [switch]$SkipIfExists,
        [switch]$VerifyHash
    )

    $result = [PSCustomObject]@{ Status = $null; HashVerified = $null }

    try {
        $remoteFolder = Split-Path -Path $RemotePath -Parent

        if ($IsLocal) {
            if (-not (Test-Path -LiteralPath $remoteFolder)) {
                New-Item -ItemType Directory -Path $remoteFolder -Force | Out-Null
            }

            # A local target whose destination path resolves to the exact
            # same file as the source (confirmed live: this happens when
            # the account running the script IS the source-of-truth
            # location for these files) makes Copy-Item throw "Cannot
            # overwrite the item ... with itself" -- correct behavior from
            # Copy-Item's side, but this script was treating that as a
            # failure instead of recognizing it as already-up-to-date.
            $resolvedLocal = (Resolve-Path -LiteralPath $LocalPath -ErrorAction SilentlyContinue).Path
            $resolvedRemote = if (Test-Path -LiteralPath $RemotePath) { (Resolve-Path -LiteralPath $RemotePath -ErrorAction SilentlyContinue).Path } else { $null }
            if ($resolvedLocal -and $resolvedRemote -and ($resolvedLocal -ieq $resolvedRemote)) {
                $result.Status = 'Already up to date (source is the destination)'
                $result.HashVerified = $true
                return $result
            }

            $exists = Test-Path -LiteralPath $RemotePath
            if ($exists -and $SkipIfExists) { $result.Status = 'Skipped (exists)'; return $result }
            Copy-Item -LiteralPath $LocalPath -Destination $RemotePath -Force -ErrorAction Stop
            $result.Status = if ($exists) { 'Copied (overwrote existing)' } else { 'Copied' }
        }
        else {
            Invoke-Command -Session $Session -ScriptBlock {
                param($Folder)
                if (-not (Test-Path -LiteralPath $Folder)) { New-Item -ItemType Directory -Path $Folder -Force | Out-Null }
            } -ArgumentList $remoteFolder

            $exists = Invoke-Command -Session $Session -ScriptBlock {
                param($p) Test-Path -LiteralPath $p
            } -ArgumentList $RemotePath

            if ($exists -and $SkipIfExists) { $result.Status = 'Skipped (exists)'; return $result }

            Copy-Item -LiteralPath $LocalPath -Destination $RemotePath -ToSession $Session -Force -ErrorAction Stop
            $result.Status = if ($exists) { 'Copied (overwrote existing)' } else { 'Copied' }
        }

        if ($VerifyHash) {
            $localHash = (Get-FileHash -LiteralPath $LocalPath -Algorithm SHA256 -ErrorAction Stop).Hash
            $remoteHash = Get-RemoteOrLocalFileHash -Path $RemotePath -Session $Session -IsLocal:$IsLocal
            $result.HashVerified = ($null -ne $remoteHash) -and ($localHash -eq $remoteHash)
            if (-not $result.HashVerified) {
                $result.Status = "Copied but HASH MISMATCH (local=$localHash, remote=$remoteHash)"
            }
        }
    }
    catch {
        $result.Status = "Failed: $($_.Exception.Message)"
    }

    return $result
}

# --- Setup ---
if (-not (Test-Path -LiteralPath $OutputRoot)) {
    New-Item -ItemType Directory -Path $OutputRoot -Force | Out-Null
}
$script:LogFile = Join-Path $OutputRoot "CopyFilesToServers_$stamp.log"
$manifestCsvPath = Join-Path $OutputRoot "CopyFilesToServers_Manifest_$stamp.csv"
$manifest = [System.Collections.Generic.List[PSCustomObject]]::new()

Write-Status 'INFO' "Copy-FilesToServers.ps1 v$ScriptVersion starting"
Write-Status 'INFO' "Source file(s): $($SourceFiles -join ', ')"

if (-not (Test-Path -LiteralPath $CredentialCachePath)) {
    if ($PSCmdlet.ShouldProcess($CredentialCachePath, 'Create credential cache folder')) {
        New-Item -ItemType Directory -Path $CredentialCachePath -Force | Out-Null
    }
}

$inventory = @(Import-AccountServerInventory -Path $ServerInventory)
if ($inventory.Count -eq 0) {
    throw "No usable (Account, Server) rows loaded from inventory: $ServerInventory"
}
Write-Status 'INFO' "Loaded $($inventory.Count) (Account, Server) row(s) from $ServerInventory"

$targets = @($inventory | Where-Object { Test-AccountFilterMatch -Account $_.Account -IncludePatterns $IncludeAccounts -ExcludePatterns $ExcludeAccounts })
if ($targets.Count -eq 0) {
    throw "No inventory rows matched -IncludeAccounts/-ExcludeAccounts filtering."
}
Write-Status 'INFO' "$($targets.Count) target(s) after -IncludeAccounts/-ExcludeAccounts filtering"

$currentComputerShort = ($env:COMPUTERNAME).Split('.')[0]

# --- Main loop ---
foreach ($target in $targets) {

    $account = $target.Account
    $server = $target.Server
    $domain = $target.Domain
    $serverShort = ($server).Split('.')[0]
    $isCurrentSession = ($serverShort -eq $currentComputerShort) -and ($account -eq $env:USERNAME)

    $sessionLabel = if ($isCurrentSession) { ' (this session)' } else { '' }
    Write-Status 'INFO' "==== $account @ $server$sessionLabel ===="

    $reachable = $true   # meaningless for a local target, but always defined so later references never hit an unset variable

    # WinRM reachability is read-only and never touches credentials, so it
    # runs even under -WhatIf -- gives real preflight signal (is this server
    # even reachable over VPN right now) instead of every remote target
    # showing an identical "would copy" line with no way to tell which ones
    # would actually have failed to connect.
    if (-not $isCurrentSession) {
        $reachable = [bool](Test-WSMan -ComputerName $server -ErrorAction SilentlyContinue)
        if ($reachable) {
            Write-Status 'INFO' "  WinRM reachable on $server."
        }
        else {
            Write-Status 'WARN' "  WinRM NOT reachable on $server (VPN scope, firewall, or WinRM service) -- this target will fail once run for real."
        }
    }

    if (-not $PSCmdlet.ShouldProcess("$account@$server", 'Copy files')) {
        foreach ($src in $SourceFiles) {
            $manifest.Add([PSCustomObject]@{ Account = $account; Server = $server; SourceFile = $src; Destination = ''; Status = 'Skipped (WhatIf)'; HashVerified = ''; Notes = $(if (-not $isCurrentSession -and -not $reachable) { 'WinRM unreachable' } else { '' }) })
        }
        continue
    }

    $session = $null
    try {
        if (-not $isCurrentSession) {
            if (-not $reachable) {
                throw "WinRM not reachable on '$server' (VPN scope, firewall, or WinRM service -- checked via Test-WSMan)."
            }
            $qualifiedAccount = if ($domain) { "$domain\$account" } else { $account }
            $cred = Get-CachedCredential -Account $qualifiedAccount
            $session = New-PSSession -ComputerName $server -Credential $cred -Authentication Negotiate -ErrorAction Stop
        }

        $destProfileRoot = "C:\Users\$account\$DestFolderRelativeToProfile"

        foreach ($src in $SourceFiles) {
            $fileName = Split-Path -Path $src -Leaf
            $destPath = Join-Path $destProfileRoot $fileName

            $copyResult = Copy-FileToTarget -LocalPath $src -RemotePath $destPath `
                -Session $session -IsLocal:$isCurrentSession -SkipIfExists:$SkipExisting -VerifyHash:(-not $SkipHashVerification)

            $level = if (($copyResult.Status -like 'Copied*' -or $copyResult.Status -like 'Already up to date*') -and $copyResult.Status -notlike '*MISMATCH*') { 'OK' }
                     elseif ($copyResult.Status -like 'Skipped*') { 'SKIP' }
                     else { 'FAIL' }
            $hashNote = if ($SkipHashVerification) { '(not checked)' } elseif ($copyResult.HashVerified -eq $true) { 'verified' } elseif ($copyResult.HashVerified -eq $false) { 'MISMATCH' } else { '' }
            Write-Status $level "  $fileName -> $destPath : $($copyResult.Status) [hash: $hashNote]"

            $manifest.Add([PSCustomObject]@{
                Account      = $account
                Server       = $server
                SourceFile   = $src
                Destination  = $destPath
                Status       = $copyResult.Status
                HashVerified = $hashNote
                Notes        = ''
            })
        }
    }
    catch {
        Write-Status 'FAIL' "  $account@$server failed: $($_.Exception.Message)"
        foreach ($src in $SourceFiles) {
            $manifest.Add([PSCustomObject]@{ Account = $account; Server = $server; SourceFile = $src; Destination = ''; Status = "Failed: $($_.Exception.Message)"; HashVerified = ''; Notes = '' })
        }
    }
    finally {
        if ($session) { Remove-PSSession -Session $session -ErrorAction SilentlyContinue }
    }
}

# --- Manifest + summary ---
# -NoTypeInformation is the default (and obsolete) from PowerShell 6 on;
# Windows PowerShell 5.1 still needs it to keep the #TYPE line out.
$exportCsvParams = @{ Path = $manifestCsvPath; Encoding = 'UTF8' }
if ($PSVersionTable.PSVersion.Major -lt 6) { $exportCsvParams['NoTypeInformation'] = $true }
$manifest | Export-Csv @exportCsvParams

$copied = @($manifest | Where-Object { ($_.Status -like 'Copied*' -or $_.Status -like 'Already up to date*') -and $_.Status -notlike '*MISMATCH*' }).Count
$skipped = @($manifest | Where-Object { $_.Status -like 'Skipped*' }).Count
$failed = @($manifest | Where-Object { $_.Status -like 'Failed*' -or $_.Status -like '*MISMATCH*' }).Count

Write-Status 'INFO' '================================================================'
Write-Status 'INFO' "  DONE -- Copied: $copied | Skipped: $skipped | Failed/Mismatch: $failed"
Write-Status 'INFO' "  Manifest : $manifestCsvPath"
Write-Status 'INFO' "  Log      : $script:LogFile"
Write-Status 'INFO' '================================================================'
if ($failed -gt 0) {
    Write-Status 'WARN' 'Some copies failed or failed hash verification -- check the manifest/log before assuming servers are in sync.'
}
# End of Script
