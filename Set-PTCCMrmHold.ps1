#Requires -Version 7.0

<#
.SYNOPSIS
    Turns the Exchange Online retention hold on (or off) for a list of mailboxes.

.DESCRIPTION
    Pauses retention (MRM) processing on mailboxes during a mailbox migration, so the retention
    policy does not move or delete newly migrated items mid-copy, and turns it back on afterwards.

    The mailbox list comes from -InputPath (.csv or .txt). Client values (admin account, output
    folder, file-name prefix) come from the client profile given with -ProfilePath; a matching
    parameter overrides the profile.

    Flow:
      1. Reads and checks the mailbox list (address format, duplicates, exclusions). Any invalid
         row stops the run before sign-in.
      2. Signs in to Exchange Online as -AdminUpn and stops if another account signed in.
      3. Reads the current RetentionHoldEnabled and RetentionPolicy of every mailbox.
      4. Plans one outcome per mailbox: change, already compliant, skipped (no retention policy),
         not found, or read error.
      5. One confirmation for the whole run (skipped with -Force), then sets the hold on the
         mailboxes that need it and reads each one back to verify.
      6. Writes a results CSV and a log, and prints a summary based on the verified state.

    Use -WhatIf for a dry run: sign-in and read only; nothing is changed. Rerunning is safe:
    mailboxes already in the requested state are reported as AlreadyCompliant.

    Local writes: log and results CSV under -OutputFolder. Tenant writes: RetentionHoldEnabled
    on the listed mailboxes only (Set-Mailbox).

.PARAMETER ProfilePath
    Client profile (.psd1, profile format 1). Supplies Accounts.AdminAccount, Paths.LocalOutputRoot
    and ArtifactPrefix for any parameter not passed.

.PARAMETER InputPath
    Mailbox list. .csv: one row per mailbox, address in -EmailColumn (or the first of DestinationEmail,
    Mailbox, PrimarySmtpAddress, UserPrincipalName, EmailAddress, Email). .txt: one address per line;
    blank lines and lines starting with # are ignored.

.PARAMETER EmailColumn
    CSV column that holds the mailbox address. Default: detected (see -InputPath).

.PARAMETER ExcludePattern
    Optional -like patterns; matching addresses are left out and counted (for example '*@staging.contoso.com').

.PARAMETER Release
    Turns the hold off (RetentionHoldEnabled = $false) instead of on. Run after the migration is
    verified complete.

.PARAMETER IncludeMailboxesWithoutPolicy
    Also change mailboxes that have no retention policy. Default: they are skipped, because without
    a policy there is no MRM processing to pause.

.PARAMETER AdminUpn
    Exchange administrator account to sign in with. The run stops right after sign-in if another
    account signed in. Default: Accounts.AdminAccount from the profile.

.PARAMETER OutputFolder
    Folder for the log and results CSV. Default: <Paths.LocalOutputRoot>\MrmHold from the profile.

.PARAMETER Force
    Skips the single run-level confirmation.

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    .\Set-PTCCMrmHold.ps1 -ProfilePath "$HOME\OneDrive - ProteconTech\Documents\ScriptData\Contoso\ClientProfile.psd1" -InputPath "$HOME\OneDrive - ProteconTech\Documents\ScriptData\Contoso\Mailboxes.csv" -WhatIf

    Dry run: shows which mailboxes would get the hold, which already have it and which are skipped.

.EXAMPLE
    .\Set-PTCCMrmHold.ps1 -ProfilePath "$HOME\OneDrive - ProteconTech\Documents\ScriptData\Contoso\ClientProfile.psd1" -InputPath "$HOME\OneDrive - ProteconTech\Documents\ScriptData\Contoso\Mailboxes.csv"

    Turns the hold on before the mailbox migration starts, after one confirmation.

.EXAMPLE
    .\Set-PTCCMrmHold.ps1 -InputPath .\Mailboxes.txt -AdminUpn admin@contoso.com -OutputFolder .\MrmHold -Release -WhatIf

    Without a profile: previews releasing the hold after the migration.

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : PowerShell 7 (ExchangeOnlineManagement 3.0.0 or later)

    Changelog
    2.0.0 (2026-12-09) Renamed and made client-neutral: the mailbox list is read from -InputPath
                       (CSV or TXT) instead of being written into the script; admin account,
                       output folder and file-name prefix come from the client profile or
                       parameters. Read before write (AlreadyCompliant on rerun), one run-level
                       confirmation, read-back verification after each change, -WhatIf through
                       ShouldProcess, signed-in account check, results CSV and log, exit codes.
    Earlier versions were client-specific; their history is kept in the client project
    records, not in this script.

    Exit codes: 0 done (skipped and not-found mailboxes are reported, not failures);
                1 one or more changes failed or could not be verified;
                2 input, profile, module or sign-in problem (nothing changed).

    If the script was downloaded or synced and will not start, run Unblock-File on it.
    Reference: https://learn.microsoft.com/powershell/module/exchange/set-mailbox
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$ProfilePath,

    [string]$InputPath,

    [string]$EmailColumn,

    [string[]]$ExcludePattern = @(),

    [switch]$Release,

    [switch]$IncludeMailboxesWithoutPolicy,

    [ValidatePattern('^[^@\s]+@[^@\s]+\.[^@\s]+$')]
    [string]$AdminUpn,

    [string]$OutputFolder,

    [switch]$Force,

    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$ScriptName = 'Set-PTCCMrmHold'
$ScriptVersion = '2.0.0'
if ($Version) {
    Write-Output "$ScriptName $ScriptVersion"
    return
}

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

#region Helpers

$script:LogPath = $null

function Write-PTCCLog {
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string]$Message,
        [ValidateSet('INFO', 'WARN', 'ERROR', 'SUCCESS')][string]$Level = 'INFO'
    )
    $stamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
    switch ($Level) {
        'WARN' { Write-Warning -Message $Message }
        'ERROR' { Write-Information -MessageData "ERROR: $Message" }
        'SUCCESS' { Write-Information -MessageData "OK: $Message" }
        default { Write-Information -MessageData $Message }
    }
    if ($script:LogPath) {
        $savedWhatIf = $WhatIfPreference
        $WhatIfPreference = $false
        try { Add-Content -LiteralPath $script:LogPath -Value "$stamp [$Level] $Message" -Encoding UTF8 }
        finally { $WhatIfPreference = $savedWhatIf }
    }
}

function Get-PTCCPropertyValue {
    param([AllowNull()][object]$InputObject, [Parameter(Mandatory)][string]$Name)
    if ($null -eq $InputObject) { return $null }
    if ($InputObject.PSObject.Properties.Name -contains $Name) { return $InputObject.$Name }
    return $null
}

function Read-PTCCMailboxList {
    <#
    .SYNOPSIS
        Reads mailbox addresses from a .csv or .txt file and checks them.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [string]$Column,
        [string[]]$Exclude = @()
    )
    $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    $rows = [System.Collections.Generic.List[object]]::new()
    $usedColumn = ''
    if ($extension -eq '.csv') {
        $records = @(Import-Csv -LiteralPath $Path)
        if ($records.Count -eq 0) { throw "The input file has no rows: $Path" }
        $names = @($records[0].PSObject.Properties.Name)
        if ($Column) {
            if ($names -notcontains $Column) { throw "Column '$Column' not found in $Path. Columns: $($names -join ', ')" }
            $usedColumn = $Column
        }
        else {
            foreach ($candidate in @('DestinationEmail', 'Mailbox', 'PrimarySmtpAddress', 'UserPrincipalName', 'EmailAddress', 'Email')) {
                if ($names -contains $candidate) { $usedColumn = $candidate; break }
            }
            if (-not $usedColumn) { throw "No mailbox column found in $Path. Pass -EmailColumn. Columns: $($names -join ', ')" }
        }
        $line = 1
        foreach ($record in $records) {
            $line++
            $rows.Add([pscustomobject]@{ Line = $line; Value = [string]$record.$usedColumn })
        }
    }
    elseif ($extension -eq '.txt') {
        $usedColumn = '(text lines)'
        $line = 0
        foreach ($text in [System.IO.File]::ReadAllLines($Path)) {
            $line++
            $trimmed = $text.Trim()
            if ($trimmed -eq '' -or $trimmed.StartsWith('#')) { continue }
            $rows.Add([pscustomobject]@{ Line = $line; Value = $trimmed })
        }
    }
    else {
        throw "Input file must be .csv or .txt: $Path"
    }

    $valid = [System.Collections.Generic.List[string]]::new()
    $invalid = [System.Collections.Generic.List[object]]::new()
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $duplicates = 0
    $excluded = 0
    foreach ($row in $rows) {
        $address = ([string]$row.Value).Trim()
        if ($address -eq '') {
            $invalid.Add([pscustomobject]@{ Line = $row.Line; Value = '(blank)' })
            continue
        }
        if ($address -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
            $invalid.Add([pscustomobject]@{ Line = $row.Line; Value = $address })
            continue
        }
        $isExcluded = $false
        foreach ($pattern in $Exclude) { if ($address -like $pattern) { $isExcluded = $true; break } }
        if ($isExcluded) { $excluded++; continue }
        if (-not $seen.Add($address)) { $duplicates++; continue }
        $valid.Add($address.ToLowerInvariant())
    }
    return [pscustomobject]@{
        Column     = $usedColumn
        Rows       = $rows.Count
        Mailboxes  = $valid.ToArray()
        Invalid    = $invalid.ToArray()
        Duplicates = $duplicates
        Excluded   = $excluded
    }
}

function Connect-PTCCExchange {
    <#
    .SYNOPSIS
        Loads ExchangeOnlineManagement, signs in as the expected account and checks who signed in.
    #>
    param([Parameter(Mandatory)][string]$ExpectedUpn)
    $module = @(Get-Module -ListAvailable -Name ExchangeOnlineManagement | Sort-Object -Property Version -Descending)
    if ($module.Count -eq 0) {
        throw 'ExchangeOnlineManagement is not installed. Install it with: Install-Module ExchangeOnlineManagement -Scope CurrentUser'
    }
    if ($module[0].Version -lt [version]'3.0.0') {
        throw "ExchangeOnlineManagement $($module[0].Version) is too old; 3.0.0 or later is required (Update-Module ExchangeOnlineManagement)."
    }
    Import-Module -Name ExchangeOnlineManagement -MinimumVersion 3.0.0 -WarningAction SilentlyContinue
    Write-PTCCLog -Message "ExchangeOnlineManagement $($module[0].Version) loaded."

    # Sign-in and the connection check are read-only; keep them running under -WhatIf.
    $savedWhatIf = $WhatIfPreference
    $WhatIfPreference = $false
    try {
        Connect-ExchangeOnline -UserPrincipalName $ExpectedUpn -ShowBanner:$false -ErrorAction Stop
        $connections = @(Get-ConnectionInformation | Where-Object -FilterScript { [string](Get-PTCCPropertyValue -InputObject $_ -Name 'State') -eq 'Connected' })
    }
    finally {
        $WhatIfPreference = $savedWhatIf
    }
    if ($connections.Count -eq 0) { throw 'Sign-in finished but no Exchange Online connection is active.' }
    $signedIn = [string](Get-PTCCPropertyValue -InputObject $connections[-1] -Name 'UserPrincipalName')
    if ($signedIn -ne $ExpectedUpn) {
        throw "Signed in as '$signedIn', expected '$ExpectedUpn'. Nothing was changed. Sign out of the other account and rerun."
    }
    Write-PTCCLog -Message "Signed in to Exchange Online as $signedIn." -Level SUCCESS
}

function Get-PTCCMailboxRetention {
    <#
    .SYNOPSIS
        Reads the retention settings of one mailbox. Never throws: the State property says what happened.
    #>
    param([Parameter(Mandatory)][string]$Identity)
    try {
        $mailbox = Get-EXOMailbox -Identity $Identity -PropertySets Retention, Minimum -ErrorAction Stop
        return [pscustomobject]@{
            State         = 'Found'
            DisplayName   = [string](Get-PTCCPropertyValue -InputObject $mailbox -Name 'DisplayName')
            RecipientType = [string](Get-PTCCPropertyValue -InputObject $mailbox -Name 'RecipientTypeDetails')
            Policy        = [string](Get-PTCCPropertyValue -InputObject $mailbox -Name 'RetentionPolicy')
            Hold          = [bool](Get-PTCCPropertyValue -InputObject $mailbox -Name 'RetentionHoldEnabled')
            Error         = ''
        }
    }
    catch {
        $message = ($_.Exception.Message -split "`n")[0].Trim()
        $state = $(if ($message -match "couldn't be found|could not be found|doesn't exist|does not exist|not found") { 'NotFound' } else { 'ReadError' })
        return [pscustomobject]@{ State = $state; DisplayName = ''; RecipientType = ''; Policy = ''; Hold = $null; Error = $message }
    }
}

function ConvertTo-PTCCResultRow {
    param(
        [Parameter(Mandatory)][string]$Mailbox,
        [Parameter(Mandatory)][object]$Before,
        [Parameter(Mandatory)][string]$Outcome,
        [AllowNull()][object]$HoldAfter,
        [AllowEmptyString()][string]$Detail = ''
    )
    return [pscustomobject]@{
        Mailbox         = $Mailbox
        DisplayName     = $Before.DisplayName
        RecipientType   = $Before.RecipientType
        RetentionPolicy = $Before.Policy
        HoldBefore      = $Before.Hold
        HoldAfter       = $HoldAfter
        Outcome         = $Outcome
        Detail          = $Detail
        Timestamp       = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
    }
}

#endregion Helpers

$started = Get-Date
$target = -not $Release.IsPresent
$actionText = $(if ($Release) { 'Release (RetentionHoldEnabled = False)' } else { 'Hold (RetentionHoldEnabled = True)' })
Write-Information -MessageData "== $ScriptName $ScriptVersion =="
Write-Information -MessageData "Started : $($started.ToString('yyyy-MM-dd HH:mm:ss zzz'))"
Write-Information -MessageData "Action  : $actionText$(if ($WhatIfPreference) { ' [WhatIf: nothing is changed]' })"

$exitCode = 0
$connected = $false
try {
    # --- Inputs and client values (a parameter wins over the profile) ---
    $clientProfile = $null
    if ($ProfilePath) { $clientProfile = Import-PTCCClientProfile -Path $ProfilePath }
    if (-not $InputPath) { throw 'Pass -InputPath (the .csv or .txt mailbox list).' }
    $resolvedInput = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($InputPath)
    if (-not (Test-Path -LiteralPath $resolvedInput -PathType Leaf)) { throw "Input file not found: $resolvedInput" }
    if (-not $AdminUpn) { $AdminUpn = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Accounts.AdminAccount' -ParameterName 'AdminUpn' -Pattern '^[^@\s]+@[^@\s]+\.[^@\s]+$' -Required }
    if (-not $OutputFolder) { $OutputFolder = Join-Path -Path (Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Paths.LocalOutputRoot' -ParameterName 'OutputFolder' -Required) -ChildPath 'MrmHold' }
    $artifactPrefix = [string](Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'ArtifactPrefix' -Default 'PTCC')
    if ($artifactPrefix -notmatch '^[A-Za-z0-9_-]+$') { throw "ArtifactPrefix '$artifactPrefix' may only contain letters, digits, '_' and '-'." }

    $list = Read-PTCCMailboxList -Path $resolvedInput -Column $EmailColumn -Exclude $ExcludePattern
    if (@($list.Invalid).Count -gt 0) {
        foreach ($bad in $list.Invalid) { Write-Warning -Message "Input line $($bad.Line): not a mailbox address: $($bad.Value)" }
        throw "$(@($list.Invalid).Count) input row(s) are not valid mailbox addresses. Fix the input file; nothing was changed."
    }
    if (@($list.Mailboxes).Count -eq 0) { throw 'The input file lists no mailboxes after exclusions and duplicates.' }

    # --- Output folder, log and results (local writes run under -WhatIf too) ---
    $savedWhatIf = $WhatIfPreference
    $WhatIfPreference = $false
    try {
        $resolvedOutput = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputFolder)
        if (-not (Test-Path -LiteralPath $resolvedOutput -PathType Container)) { $null = New-Item -ItemType Directory -Path $resolvedOutput -Force }
    }
    finally { $WhatIfPreference = $savedWhatIf }
    $runStamp = $started.ToString('yyyyMMdd-HHmmss')
    $modeTag = $(if ($Release) { 'Release' } else { 'Hold' })
    $script:LogPath = Join-Path -Path $resolvedOutput -ChildPath "$artifactPrefix-MrmHold-$modeTag-$runStamp.log"
    $resultsPath = Join-Path -Path $resolvedOutput -ChildPath "$artifactPrefix-MrmHold-$modeTag-$runStamp.csv"

    Write-PTCCLog -Message "$ScriptName $ScriptVersion started $($started.ToString('yyyy-MM-dd HH:mm:ss zzz')); action $actionText; WhatIf $WhatIfPreference."
    Write-PTCCLog -Message "Input: $resolvedInput (column $($list.Column)): $($list.Rows) rows, $(@($list.Mailboxes).Count) mailboxes, $($list.Duplicates) duplicates, $($list.Excluded) excluded."

    # --- Sign in ---
    Connect-PTCCExchange -ExpectedUpn $AdminUpn
    $connected = $true

    # --- Read current state and plan ---
    $results = [System.Collections.Generic.List[object]]::new()
    $toChange = [System.Collections.Generic.List[object]]::new()
    $total = @($list.Mailboxes).Count
    $index = 0
    foreach ($mailbox in $list.Mailboxes) {
        $index++
        Write-Progress -Activity 'Reading retention settings' -Status "$index of $total : $mailbox" -PercentComplete ([int](100 * $index / $total))
        $before = Get-PTCCMailboxRetention -Identity $mailbox
        switch ($before.State) {
            'NotFound' { $results.Add((ConvertTo-PTCCResultRow -Mailbox $mailbox -Before $before -Outcome 'NotFound' -HoldAfter $null -Detail $before.Error)) }
            'ReadError' { $results.Add((ConvertTo-PTCCResultRow -Mailbox $mailbox -Before $before -Outcome 'Failed' -HoldAfter $null -Detail "Read failed: $($before.Error)")) }
            default {
                if ([string]::IsNullOrWhiteSpace($before.Policy) -and -not $IncludeMailboxesWithoutPolicy -and $before.Hold -ne $target) {
                    $results.Add((ConvertTo-PTCCResultRow -Mailbox $mailbox -Before $before -Outcome 'Skipped' -HoldAfter $before.Hold -Detail 'No retention policy (use -IncludeMailboxesWithoutPolicy to change it anyway)'))
                }
                elseif ($before.Hold -eq $target) {
                    $results.Add((ConvertTo-PTCCResultRow -Mailbox $mailbox -Before $before -Outcome 'AlreadyCompliant' -HoldAfter $before.Hold))
                }
                else {
                    $toChange.Add([pscustomobject]@{ Mailbox = $mailbox; Before = $before })
                }
            }
        }
    }
    Write-Progress -Activity 'Reading retention settings' -Completed
    Write-PTCCLog -Message "Plan: $($toChange.Count) to change, $(@($results | Where-Object -FilterScript { $_.Outcome -eq 'AlreadyCompliant' }).Count) already compliant, $(@($results | Where-Object -FilterScript { $_.Outcome -eq 'Skipped' }).Count) skipped, $(@($results | Where-Object -FilterScript { $_.Outcome -eq 'NotFound' }).Count) not found, $(@($results | Where-Object -FilterScript { $_.Outcome -eq 'Failed' }).Count) read errors."

    # --- One confirmation, then change and verify ---
    $proceed = $true
    if ($toChange.Count -gt 0 -and -not $WhatIfPreference -and -not $Force) {
        $proceed = $PSCmdlet.ShouldContinue("Set RetentionHoldEnabled to $target on $($toChange.Count) mailbox(es) signed in as $AdminUpn?", "$ScriptName $ScriptVersion")
        if (-not $proceed) { Write-PTCCLog -Message 'Declined at the confirmation; nothing was changed.' -Level WARN }
    }
    $index = 0
    foreach ($item in $toChange) {
        $index++
        Write-Progress -Activity "Setting RetentionHoldEnabled to $target" -Status "$index of $($toChange.Count) : $($item.Mailbox)" -PercentComplete ([int](100 * $index / [math]::Max(1, $toChange.Count)))
        if (-not $proceed) {
            $results.Add((ConvertTo-PTCCResultRow -Mailbox $item.Mailbox -Before $item.Before -Outcome 'Skipped' -HoldAfter $item.Before.Hold -Detail 'Declined at the confirmation'))
            continue
        }
        if (-not $PSCmdlet.ShouldProcess($item.Mailbox, "Set RetentionHoldEnabled to $target")) {
            $results.Add((ConvertTo-PTCCResultRow -Mailbox $item.Mailbox -Before $item.Before -Outcome 'WhatIf' -HoldAfter $item.Before.Hold -Detail "Would set RetentionHoldEnabled to $target"))
            continue
        }
        try {
            Set-Mailbox -Identity $item.Mailbox -RetentionHoldEnabled $target -Confirm:$false -ErrorAction Stop
        }
        catch {
            $message = ($_.Exception.Message -split "`n")[0].Trim()
            Write-PTCCLog -Message "$($item.Mailbox): change failed: $message" -Level ERROR
            $results.Add((ConvertTo-PTCCResultRow -Mailbox $item.Mailbox -Before $item.Before -Outcome 'Failed' -HoldAfter $item.Before.Hold -Detail "Set-Mailbox failed: $message"))
            continue
        }
        # Read back; Exchange can take a moment to return the new value.
        $after = $null
        for ($attempt = 1; $attempt -le 3; $attempt++) {
            $after = Get-PTCCMailboxRetention -Identity $item.Mailbox
            if ($after.State -eq 'Found' -and $after.Hold -eq $target) { break }
            if ($attempt -lt 3) { Start-Sleep -Seconds 5 }
        }
        if ($after.State -eq 'Found' -and $after.Hold -eq $target) {
            $results.Add((ConvertTo-PTCCResultRow -Mailbox $item.Mailbox -Before $item.Before -Outcome 'Changed' -HoldAfter $after.Hold))
            Write-PTCCLog -Message "$($item.Mailbox): RetentionHoldEnabled $($item.Before.Hold) -> $($after.Hold) (verified)." -Level SUCCESS
        }
        else {
            $detail = $(if ($after.State -ne 'Found') { "Read-back failed: $($after.Error)" } else { "Read-back shows RetentionHoldEnabled $($after.Hold)" })
            $results.Add((ConvertTo-PTCCResultRow -Mailbox $item.Mailbox -Before $item.Before -Outcome 'Failed' -HoldAfter $after.Hold -Detail $detail))
            Write-PTCCLog -Message "$($item.Mailbox): $detail" -Level ERROR
        }
    }
    Write-Progress -Activity "Setting RetentionHoldEnabled to $target" -Completed

    # --- Results CSV (written under -WhatIf too) ---
    $savedWhatIf = $WhatIfPreference
    $WhatIfPreference = $false
    try { $results | Export-Csv -LiteralPath $resultsPath -Encoding UTF8 }
    finally { $WhatIfPreference = $savedWhatIf }

    # --- Summary from the verified results ---
    $count = @{}
    foreach ($name in @('Changed', 'AlreadyCompliant', 'WhatIf', 'Skipped', 'NotFound', 'Failed')) {
        $count[$name] = @($results | Where-Object -FilterScript { $_.Outcome -eq $name }).Count
    }
    Write-PTCCLog -Message "Summary: $total mailboxes; Changed $($count.Changed), AlreadyCompliant $($count.AlreadyCompliant), WhatIf $($count.WhatIf), Skipped $($count.Skipped), NotFound $($count.NotFound), Failed $($count.Failed)."
    Write-PTCCLog -Message "Results: $resultsPath"
    Write-PTCCLog -Message "Log    : $($script:LogPath)"

    if ($count.Failed -gt 0) {
        $exitCode = 1
        Write-PTCCLog -Message "$($count.Failed) mailbox(es) failed or could not be verified; see the results CSV. Rerunning retries only those." -Level WARN
    }
    if ($count.NotFound -gt 0) { Write-PTCCLog -Message "$($count.NotFound) mailbox(es) were not found; check the addresses in the input file." -Level WARN }
    if ($count.WhatIf -gt 0) {
        Write-PTCCLog -Message "WhatIf: $($count.WhatIf) mailbox(es) would change. Nothing was committed; rerun without -WhatIf to apply."
    }
    elseif ($count.Failed -eq 0 -and ($count.Changed + $count.AlreadyCompliant) -gt 0) {
        $state = $(if ($Release) { 'off' } else { 'on' })
        Write-PTCCLog -Message "Retention hold is $state on every mailbox that has a retention policy (verified)." -Level SUCCESS
        if (-not $Release) { Write-PTCCLog -Message 'After the migration is verified, release the hold with the same input file and -Release (preview with -WhatIf first).' }
    }
}
catch {
    Write-PTCCLog -Message $_.Exception.Message -Level ERROR
    $exitCode = 2
}
finally {
    if ($connected) {
        $savedWhatIf = $WhatIfPreference
        $WhatIfPreference = $false
        try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue }
        catch { Write-Verbose -Message "Disconnect failed: $($_.Exception.Message)" }
        finally { $WhatIfPreference = $savedWhatIf }
    }
    $ended = Get-Date
    Write-Information -MessageData "Ended   : $($ended.ToString('yyyy-MM-dd HH:mm:ss zzz')) (duration $([math]::Floor(($ended - $started).TotalMinutes)) min $(($ended - $started).Seconds) s)"
    Write-Information -MessageData "== $ScriptName $ScriptVersion finished, exit code $exitCode =="
}
exit $exitCode

# End of Script
