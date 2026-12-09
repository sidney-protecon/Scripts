#Requires -Version 7.0

<#
.SYNOPSIS
    Reports the Exchange Online retention hold status of a list of mailboxes. Read-only.

.DESCRIPTION
    Shows which mailboxes still have RetentionHoldEnabled on (for example a hold set before a
    mailbox migration and never released) and which are back to normal retention (MRM) processing.

    The mailbox list comes from -InputPath (.csv or .txt). Client values (admin account, output
    folder, file-name prefix) come from the client profile given with -ProfilePath; a matching
    parameter overrides the profile.

    Status per mailbox:
      HoldActive   : RetentionHoldEnabled is on; MRM is paused and needs releasing.
      HoldInactive : RetentionHoldEnabled is off and a retention policy applies; MRM runs normally.
      NoPolicy     : hold off and no retention policy assigned.
      NotFound     : the mailbox does not exist in the tenant.
      ReadError    : the mailbox could not be read (see the Detail column).

    This script changes nothing. To release holds, use Set-PTCCMrmHold.ps1 -Release with the
    same input file.

    Local writes: log and report (CSV, or XLSX with -OutputFormat Xlsx) under -OutputFolder.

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

.PARAMETER OnlyShowActive
    The report lists only HoldActive, NotFound and ReadError mailboxes (the summary still counts all).

.PARAMETER OutputFormat
    Csv (default) or Xlsx. Xlsx needs the ImportExcel module.

.PARAMETER AdminUpn
    Exchange administrator (or reader) account to sign in with. The run stops right after sign-in if
    another account signed in. Default: Accounts.AdminAccount from the profile.

.PARAMETER OutputFolder
    Folder for the log and report. Default: <Paths.LocalOutputRoot>\MrmHold from the profile.

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    .\Get-PTCCMrmHoldStatus.ps1 -ProfilePath "$HOME\OneDrive - ProteconTech\Documents\ScriptData\Contoso\ClientProfile.psd1" -InputPath "$HOME\OneDrive - ProteconTech\Documents\ScriptData\Contoso\Mailboxes.csv"

    Reports the hold status of every mailbox in the list.

.EXAMPLE
    .\Get-PTCCMrmHoldStatus.ps1 -InputPath .\Mailboxes.txt -AdminUpn admin@contoso.com -OutputFolder .\MrmHold -OnlyShowActive -OutputFormat Xlsx

    Without a profile: Excel report of the mailboxes whose hold is still on.

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : PowerShell 7 (ExchangeOnlineManagement 3.0.0 or later; ImportExcel for -OutputFormat Xlsx)

    Changelog
    2.0.0 (2026-12-09) Renamed and made client-neutral: mailbox list from -InputPath (CSV or TXT,
                       column detected or -EmailColumn) with address checks; admin account, output
                       folder and file-name prefix from the client profile or parameters; no client
                       defaults left. Read-only: the -ReleaseHolds switch is removed (releasing is
                       done by Set-PTCCMrmHold.ps1 -Release). A mailbox with the hold on is now
                       HoldActive even without a retention policy (it was reported as NO POLICY).
                       CSV report by default (XLSX optional), signed-in account check, log, exit codes.
    Earlier versions were client-specific; their history is kept in the client project
    records, not in this script.

    Exit codes: 0 report written; 1 report written but some mailboxes could not be read;
                2 input, profile, module or sign-in problem (no report).

    If the script was downloaded or synced and will not start, run Unblock-File on it.
    Reference: https://learn.microsoft.com/powershell/module/exchange/get-exomailbox
#>

[CmdletBinding()]
param(
    [string]$ProfilePath,

    [string]$InputPath,

    [string]$EmailColumn,

    [string[]]$ExcludePattern = @(),

    [switch]$OnlyShowActive,

    [ValidateSet('Csv', 'Xlsx')]
    [string]$OutputFormat = 'Csv',

    [ValidatePattern('^[^@\s]+@[^@\s]+\.[^@\s]+$')]
    [string]$AdminUpn,

    [string]$OutputFolder,

    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$ScriptName = 'Get-PTCCMrmHoldStatus'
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


#endregion Helpers

$started = Get-Date
Write-Information -MessageData "== $ScriptName $ScriptVersion (read-only) =="
Write-Information -MessageData "Started : $($started.ToString('yyyy-MM-dd HH:mm:ss zzz'))"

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
    if ($OutputFormat -eq 'Xlsx' -and -not (Get-Module -ListAvailable -Name ImportExcel)) {
        throw 'ImportExcel is not installed (needed for -OutputFormat Xlsx). Install it with: Install-Module ImportExcel -Scope CurrentUser, or use -OutputFormat Csv.'
    }

    $list = Read-PTCCMailboxList -Path $resolvedInput -Column $EmailColumn -Exclude $ExcludePattern
    if (@($list.Invalid).Count -gt 0) {
        foreach ($bad in $list.Invalid) { Write-Warning -Message "Input line $($bad.Line): not a mailbox address: $($bad.Value)" }
        throw "$(@($list.Invalid).Count) input row(s) are not valid mailbox addresses. Fix the input file."
    }
    if (@($list.Mailboxes).Count -eq 0) { throw 'The input file lists no mailboxes after exclusions and duplicates.' }

    $resolvedOutput = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputFolder)
    if (-not (Test-Path -LiteralPath $resolvedOutput -PathType Container)) { $null = New-Item -ItemType Directory -Path $resolvedOutput -Force }
    $runStamp = $started.ToString('yyyyMMdd-HHmmss')
    $script:LogPath = Join-Path -Path $resolvedOutput -ChildPath "$artifactPrefix-MrmHoldStatus-$runStamp.log"
    $reportPath = Join-Path -Path $resolvedOutput -ChildPath "$artifactPrefix-MrmHoldStatus-$runStamp.$($OutputFormat.ToLowerInvariant())"

    Write-PTCCLog -Message "$ScriptName $ScriptVersion started $($started.ToString('yyyy-MM-dd HH:mm:ss zzz')) (read-only)."
    Write-PTCCLog -Message "Input: $resolvedInput (column $($list.Column)): $($list.Rows) rows, $(@($list.Mailboxes).Count) mailboxes, $($list.Duplicates) duplicates, $($list.Excluded) excluded."

    Connect-PTCCExchange -ExpectedUpn $AdminUpn
    $connected = $true

    # --- Read every mailbox ---
    $rows = [System.Collections.Generic.List[object]]::new()
    $total = @($list.Mailboxes).Count
    $index = 0
    foreach ($mailbox in $list.Mailboxes) {
        $index++
        Write-Progress -Activity 'Reading retention settings' -Status "$index of $total : $mailbox" -PercentComplete ([int](100 * $index / $total))
        $info = Get-PTCCMailboxRetention -Identity $mailbox
        $status = switch ($info.State) {
            'NotFound' { 'NotFound' }
            'ReadError' { 'ReadError' }
            default {
                if ($info.Hold) { 'HoldActive' }
                elseif ([string]::IsNullOrWhiteSpace($info.Policy)) { 'NoPolicy' }
                else { 'HoldInactive' }
            }
        }
        $rows.Add([pscustomobject]@{
                Mailbox              = $mailbox
                DisplayName          = $info.DisplayName
                RecipientType        = $info.RecipientType
                RetentionPolicy      = $info.Policy
                RetentionHoldEnabled = $info.Hold
                Status               = $status
                Detail               = $info.Error
                Checked              = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
            })
    }
    Write-Progress -Activity 'Reading retention settings' -Completed

    $count = @{}
    foreach ($name in @('HoldActive', 'HoldInactive', 'NoPolicy', 'NotFound', 'ReadError')) {
        $count[$name] = @($rows | Where-Object -FilterScript { $_.Status -eq $name }).Count
    }
    $reportRows = @($rows)
    if ($OnlyShowActive) { $reportRows = @($rows | Where-Object -FilterScript { $_.Status -in @('HoldActive', 'NotFound', 'ReadError') }) }

    if ($OutputFormat -eq 'Xlsx') {
        Import-Module -Name ImportExcel -WarningAction SilentlyContinue
        $reportRows | Export-Excel -Path $reportPath -WorksheetName 'MRM hold status' -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
    }
    else {
        $reportRows | Export-Csv -LiteralPath $reportPath -Encoding UTF8
    }

    Write-PTCCLog -Message "Summary: $total mailboxes; HoldActive $($count.HoldActive), HoldInactive $($count.HoldInactive), NoPolicy $($count.NoPolicy), NotFound $($count.NotFound), ReadError $($count.ReadError)."
    Write-PTCCLog -Message "Report : $reportPath ($(@($reportRows).Count) rows)"
    Write-PTCCLog -Message "Log    : $($script:LogPath)"
    if ($count.ReadError -gt 0) {
        $exitCode = 1
        Write-PTCCLog -Message "$($count.ReadError) mailbox(es) could not be read; see the Detail column." -Level WARN
    }
    if ($count.NotFound -gt 0) { Write-PTCCLog -Message "$($count.NotFound) mailbox(es) were not found; check the addresses in the input file." -Level WARN }
    if ($count.HoldActive -gt 0) {
        Write-PTCCLog -Message "$($count.HoldActive) mailbox(es) still have the retention hold on. When the migration is verified, release them with Set-PTCCMrmHold.ps1 -InputPath <same file> -Release (preview with -WhatIf first)." -Level WARN
    }
    elseif ($count.ReadError -eq 0) {
        Write-PTCCLog -Message 'No mailbox in the list has the retention hold on.' -Level SUCCESS
    }
}
catch {
    Write-PTCCLog -Message $_.Exception.Message -Level ERROR
    $exitCode = 2
}
finally {
    if ($connected) {
        try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue }
        catch { Write-Verbose -Message "Disconnect failed: $($_.Exception.Message)" }
    }
    $ended = Get-Date
    Write-Information -MessageData "Ended   : $($ended.ToString('yyyy-MM-dd HH:mm:ss zzz')) (duration $([math]::Floor(($ended - $started).TotalMinutes)) min $(($ended - $started).Seconds) s)"
    Write-Information -MessageData "== $ScriptName $ScriptVersion finished, exit code $exitCode =="
}
exit $exitCode

# End of Script
