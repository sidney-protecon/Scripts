#Requires -Version 7.0

<#
.SYNOPSIS
    Adds the client's migration service accounts as site collection admins on every hub site.

.DESCRIPTION
    Uses the SharePoint Administrator role (PIM must be active for the signed-in account) to add the
    service accounts as additional (secondary) site collection admins on every registered hub site,
    so any of them can read the hubs during migration and discovery.

    Client values (tenant, app ID, admin account, service accounts, output folder) come from the
    client profile given with -ProfilePath; a matching parameter overrides the profile.

    Method: Set-PnPTenantSite -Owners from the tenant admin connection. It adds admins and never removes
    existing ones, and works on sites where the signed-in account is not itself a site admin.

    Flow:
      1. Preflight: PowerShell 7, PnP.PowerShell, output folder.
      2. Sign in to the tenant admin site (interactive, forced fresh sign-in; never device code).
         Prints the signed-in account and proves the admin role by listing the hub sites.
      3. Before state per hub: reads current site admins where the signed-in account can already read the
         site; otherwise records "not readable yet".
      4. One confirmation for the whole run, then per hub: adds only the missing accounts (all of them when the
         before state is not readable). If the batch call fails, retries one account at a time so a single
         bad account does not block the others.
      5. After state per hub: reads the site admins again and counts accounts still missing.
      6. Writes a local CSV report and prints a summary with counts only.

    Use -WhatIf for a dry run: sign-in, hub list and before state only; nothing is changed.

    Local writes: the report CSV under -OutputFolder. Tenant writes: site collection admin additions only.

.PARAMETER ProfilePath
    Client profile (.psd1). Supplies Tenant.AdminUrl, Tenant.ClientId, Accounts.AdminAccount,
    Accounts.ServiceAccountPattern/Domain/Numbers and Paths.LocalOutputRoot for any parameter not passed.

.PARAMETER TenantAdminUrl
    Tenant admin site. Default: Tenant.AdminUrl from the profile.

.PARAMETER ClientId
    Entra app (client) ID used for the hub scripts. Default: Tenant.ClientId from the profile.

.PARAMETER AccountDomain
    UPN suffix of the service accounts. Default: Accounts.ServiceAccountDomain from the profile.

.PARAMETER AccountNumbers
    Service account numbers to add. Default: Accounts.ServiceAccountNumbers from the profile. Each
    number is put into Accounts.ServiceAccountPattern ('{0}' number, '{1}' domain).

.PARAMETER AuthMethod
    DeviceLogin (default): signs in as ExpectedAccount from any Windows session (for example a
    migration server session under another service account). Opens an InPrivate Edge window at the Microsoft device sign-in page; enter the code shown
    and sign in as ExpectedAccount. The token is requested directly from Entra ID, so Windows single
    sign-on and PnP's token cache cannot substitute the session account. Tokens stay in memory only.
    Interactive: PnP browser sign-in; only works when the Windows session is ExpectedAccount.

.PARAMETER ExpectedAccount
    The account that holds SharePoint Administrator (PIM). The run stops right after sign-in if another
    account signed in. Default: Accounts.AdminAccount from the profile.

.PARAMETER HubUrl
    Optional: limit the run to these hub URLs (for a first test on one hub). Must be registered hubs.

.PARAMETER OutputFolder
    Local folder for the report. Default: <Paths.LocalOutputRoot>\HubAdmins from the profile.

.PARAMETER SkipVerify
    Skip the before/after admin reads (faster; the report then shows Unverified).

.PARAMETER Force
    Skip the single run-level confirmation prompt.

.PARAMETER Version
    Prints the script version and exits.

.EXAMPLE
    & "$HOME\OneDrive - ProteconTech\Documents\Scripts\HubSetup\Add-PTCCHubAdmins.ps1" -ProfilePath "$HOME\OneDrive - ProteconTech\Documents\ScriptData\Contoso\ClientProfile.psd1" -WhatIf
    Dry run over all hubs: shows how many hubs, and which can already be read and how many accounts are missing.

.EXAMPLE
    & "$HOME\OneDrive - ProteconTech\Documents\Scripts\HubSetup\Add-PTCCHubAdmins.ps1" -ProfilePath "$HOME\OneDrive - ProteconTech\Documents\ScriptData\Contoso\ClientProfile.psd1" -HubUrl 'https://contoso.sharepoint.com/sites/HR-Hub'
    Applies to one hub first.

.EXAMPLE
    & "$HOME\OneDrive - ProteconTech\Documents\Scripts\HubSetup\Add-PTCCHubAdmins.ps1" -ProfilePath "$HOME\OneDrive - ProteconTech\Documents\ScriptData\Contoso\ClientProfile.psd1"
    Applies to every registered hub after one confirmation.

.NOTES
    Script    : Add-PTCCHubAdmins.ps1
    Version   : 2.0.1
    Author    : Sidney Robin, ProteconCorp, LLC; assisted by ProteconCorp, LLC's commercially containerized AI
    Contact   : sidney.robin@protecontech.com
    Copyright : (c) 2026 ProteconCorp, LLC. All rights reserved.
    License   : Proprietary to ProteconCorp, LLC. Not for distribution without written
                authorization from ProteconCorp, LLC.

    Changelog
    2.0.1 (2026-12-04) Analyzer fix: helper Update-AdminConnection renamed Connect-PTCCAdminSession
                       (it reconnects with a fresh token; no tenant change). No behaviour change.
    2.0.0 (2026-12-04) Renamed (ProteconCorp, LLC naming) and made client-neutral. All client values
                       (tenant, app ID, admin account, service accounts, output folder) now come from
                       the client profile (-ProfilePath) or the matching parameters; no client defaults
                       remain in the script. Behaviour otherwise unchanged from 1.2.2.
    Earlier versions (1.x and older) were client-specific; their history is kept in the
    client project records, not in this script.

    Validation: see the delivery notes for the checks run on this version.
    Reference: https://pnp.github.io/powershell/cmdlets/Set-PnPTenantSite.html
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$ProfilePath,

    [ValidatePattern('^https://[a-z0-9-]+-admin\.sharepoint\.com/?$')]
    [string]$TenantAdminUrl,

    [ValidatePattern('^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$')]
    [string]$ClientId,

    [ValidatePattern('^[a-z0-9.-]+\.[a-z]{2,}$')]
    [string]$AccountDomain,

    [ValidateSet('DeviceLogin', 'Interactive')]
    [string]$AuthMethod = 'DeviceLogin',

    [ValidatePattern('^[^@\s]+@[^@\s]+\.[^@\s]+$')]
    [string]$ExpectedAccount,

    [ValidateRange(1, 99)]
    [int[]]$AccountNumbers,

    [ValidatePattern('^https://[a-z0-9-]+\.sharepoint\.com/(sites|teams)/[^/\s]+/?$')]
    [string[]]$HubUrl = @(),

    [string]$OutputFolder,

    [switch]$SkipVerify,

    [switch]$Force,

    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$ScriptVersion = '2.0.1'
if ($Version) {
    Write-Output "Add-PTCCHubAdmins $ScriptVersion"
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

# Client values: a parameter wins; otherwise the client profile supplies it.
$clientProfile = $null
if ($ProfilePath) { $clientProfile = Import-PTCCClientProfile -Path $ProfilePath }
if (-not $TenantAdminUrl) { $TenantAdminUrl = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Tenant.AdminUrl' -ParameterName 'TenantAdminUrl' -Pattern '^https://[a-z0-9-]+-admin\.sharepoint\.com/?$' -Required }
if (-not $ClientId) { $ClientId = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Tenant.ClientId' -ParameterName 'ClientId' -Pattern '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$' -Required }
if (-not $AccountDomain) { $AccountDomain = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Accounts.ServiceAccountDomain' -ParameterName 'AccountDomain' -Pattern '^[a-z0-9.-]+\.[a-z]{2,}$' -Required }
if (-not $ExpectedAccount) { $ExpectedAccount = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Accounts.AdminAccount' -ParameterName 'ExpectedAccount' -Pattern '^[^@\s]+@[^@\s]+\.[^@\s]+$' -Required }
if (-not $AccountNumbers) { $AccountNumbers = @(Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Accounts.ServiceAccountNumbers' -ParameterName 'AccountNumbers' -Required | ForEach-Object -Process { [int]$_ }) }
$accountPattern = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Accounts.ServiceAccountPattern' -Required
if ($accountPattern -notmatch '\{0\}' -or $accountPattern -notmatch '\{1\}') { throw "Accounts.ServiceAccountPattern must contain {0} (number) and {1} (domain)." }
if (-not $OutputFolder) { $OutputFolder = Join-Path -Path (Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Paths.LocalOutputRoot' -ParameterName 'OutputFolder' -Required) -ChildPath 'HubAdmins' }

$RootUrl = ($TenantAdminUrl.TrimEnd('/') -replace '-admin\.sharepoint\.com$', '.sharepoint.com')
$TokenBase = "https://login.microsoftonline.com/$AccountDomain/oauth2/v2.0"
$script:RefreshToken = $null
$script:TokenCache = @{}
$script:AdminTokenUsed = $null
$accounts = @($AccountNumbers | Sort-Object -Unique | ForEach-Object -Process { ($accountPattern -f $_, $AccountDomain).ToLowerInvariant() })

#region Helpers

function Write-Section {
    param([Parameter(Mandatory)][string]$Text)
    Write-Information -MessageData ''
    Write-Information -MessageData "== $Text =="
}

function Get-Total {
    param(
        [AllowEmptyCollection()][object[]]$Rows = @(),
        [Parameter(Mandatory)][string]$Property
    )
    $total = 0
    foreach ($row in $Rows) { $total += [int]$row.$Property }
    return $total
}

function Get-SignedInUpn {
    try {
        $token = Get-PnPAccessToken -ResourceTypeName SharePoint -Decoded
        $claim = @($token.Claims | Where-Object -FilterScript { $_.Type -in @('upn', 'unique_name', 'preferred_username') })
        if ($claim.Count -gt 0) { return [string]$claim[0].Value }
    }
    catch {
        Write-Verbose -Message "Could not decode the access token: $($_.Exception.Message)"
    }
    return '(unknown - check the sign-in window)'
}

function ConvertFrom-JwtPayload {
    param([Parameter(Mandatory)][string]$Jwt)
    $part = $Jwt.Split('.')[1].Replace('-', '+').Replace('_', '/')
    switch ($part.Length % 4) { 2 { $part += '==' } 3 { $part += '=' } }
    return ([System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($part)) | ConvertFrom-Json)
}

function Get-OAuthError {
    param([Parameter(Mandatory)][System.Management.Automation.ErrorRecord]$Record)
    try {
        $body = $Record.ErrorDetails.Message | ConvertFrom-Json
        return [pscustomobject]@{ Code = [string]$body.error; Text = [string]$body.error_description }
    }
    catch {
        return [pscustomobject]@{ Code = 'unknown'; Text = $Record.Exception.Message }
    }
}

function Save-TokenResponse {
    param(
        [Parameter(Mandatory)][string]$Resource,
        [Parameter(Mandatory)][object]$Response
    )
    if ($Response.PSObject.Properties.Name -contains 'refresh_token') { $script:RefreshToken = [string]$Response.refresh_token }
    $script:TokenCache[$Resource] = @{
        Token   = [string]$Response.access_token
        Expires = (Get-Date).AddSeconds([int]$Response.expires_in)
    }
}

function Invoke-DeviceCodeSignIn {
    <# Direct device-code request to Entra ID for the tenant admin resource; returns the access token. #>
    $scope = "$($TenantAdminUrl.TrimEnd('/'))/.default offline_access"
    $dc = Invoke-RestMethod -Method Post -Uri "$TokenBase/devicecode" -Body @{ client_id = $ClientId; scope = $scope }
    Write-Information -MessageData ''
    Write-Information -MessageData "  Code: $($dc.user_code)"
    Write-Information -MessageData "  Enter it at $($dc.verification_uri) and sign in as $ExpectedAccount (with MFA)."
    try {
        Start-Process -FilePath 'msedge.exe' -ArgumentList @('--inprivate', [string]$dc.verification_uri) -WhatIf:$false
        Write-Information -MessageData '  Opened an InPrivate Edge window (no cached sign-in there).'
    }
    catch {
        Write-Warning -Message "Could not open Edge; open $($dc.verification_uri) in a private window yourself."
    }
    Write-Information -MessageData "  Waiting for the sign-in (up to $([int]([int]$dc.expires_in / 60)) minutes)..."
    $interval = [int]$dc.interval
    $deadline = (Get-Date).AddSeconds([int]$dc.expires_in)
    while ((Get-Date) -lt $deadline) {
        Start-Sleep -Seconds $interval
        try {
            $resp = Invoke-RestMethod -Method Post -Uri "$TokenBase/token" -Body @{
                grant_type  = 'urn:ietf:params:oauth:grant-type:device_code'
                client_id   = $ClientId
                device_code = [string]$dc.device_code
            }
            Save-TokenResponse -Resource $TenantAdminUrl.TrimEnd('/') -Response $resp
            return [string]$resp.access_token
        }
        catch {
            $err = Get-OAuthError -Record $_
            if ($err.Code -eq 'authorization_pending') { continue }
            if ($err.Code -eq 'slow_down') { $interval += 5; continue }
            throw "Device sign-in failed ($($err.Code)): $($err.Text)"
        }
    }
    throw 'Device sign-in timed out: the code was not used in time. Run again.'
}

function Get-ResourceToken {
    <# Returns a valid token for a SharePoint resource, refreshing from the device sign-in when needed. #>
    param([Parameter(Mandatory)][string]$Resource)
    $key = $Resource.TrimEnd('/')
    if ($script:TokenCache.ContainsKey($key) -and $script:TokenCache[$key].Expires -gt (Get-Date).AddMinutes(5)) {
        return $script:TokenCache[$key].Token
    }
    if ([string]::IsNullOrEmpty($script:RefreshToken)) { throw 'No refresh token from the device sign-in.' }
    try {
        $resp = Invoke-RestMethod -Method Post -Uri "$TokenBase/token" -Body @{
            grant_type    = 'refresh_token'
            client_id     = $ClientId
            refresh_token = $script:RefreshToken
            scope         = "$key/.default offline_access"
        }
    }
    catch {
        $err = Get-OAuthError -Record $_
        throw "Token refresh for $key failed ($($err.Code)): $($err.Text)"
    }
    Save-TokenResponse -Resource $key -Response $resp
    return [string]$resp.access_token
}

function Connect-PTCCAdminSession {
    <# DeviceLogin only: reconnects the admin connection when its token was refreshed. #>
    if ($AuthMethod -ne 'DeviceLogin') { return }
    $token = Get-ResourceToken -Resource $TenantAdminUrl
    if ($token -ne $script:AdminTokenUsed) {
        Connect-PnPOnline -Url $TenantAdminUrl -AccessToken $token
        $script:AdminTokenUsed = $token
    }
}

function Get-MissingAccount {
    <# Returns @{ Readable = bool; Missing = string[]; Error = string } for one site. #>
    param(
        [Parameter(Mandatory)][string]$SiteUrl,
        [Parameter(Mandatory)][string[]]$Wanted
    )
    try {
        if ($AuthMethod -eq 'DeviceLogin') {
            $conn = Connect-PnPOnline -Url $SiteUrl -AccessToken (Get-ResourceToken -Resource $RootUrl) -ReturnConnection
        }
        else {
            $conn = Connect-PnPOnline -Url $SiteUrl -ClientId $ClientId -Interactive -ReturnConnection
        }
        $admins = @(Get-PnPSiteCollectionAdmin -Connection $conn)
        $present = @($admins | ForEach-Object -Process {
                ([string]$_.Email).ToLowerInvariant()
                $login = ([string]$_.LoginName).ToLowerInvariant()
                if ($login.Contains('|')) { $login.Split('|')[-1] } else { $login }
            })
        $missing = @($Wanted | Where-Object -FilterScript { $present -notcontains $_ })
        return @{ Readable = $true; Missing = $missing; Error = '' }
    }
    catch {
        return @{ Readable = $false; Missing = @($Wanted); Error = $_.Exception.Message }
    }
}

#endregion Helpers

#region Banner and preflight

Write-Information -MessageData "Add-PTCCHubAdmins $ScriptVersion | WhatIf: $WhatIfPreference"
Write-Information -MessageData "PowerShell $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition)) on $env:COMPUTERNAME"
Write-Information -MessageData "Target: $TenantAdminUrl | accounts: $($accounts.Count) (numbers $($AccountNumbers | Sort-Object | Select-Object -First 1)-$($AccountNumbers | Sort-Object | Select-Object -Last 1)) | MUTATING (adds site admins; never removes)"

Write-Section -Text 'Preflight'
if ($PSVersionTable.PSEdition -ne 'Core') { throw 'Run in PowerShell 7 (pwsh), not Windows PowerShell 5.1.' }
$pnp = @(Get-Module -ListAvailable -Name PnP.PowerShell | Sort-Object -Property Version -Descending)
if ($pnp.Count -eq 0) { throw 'PnP.PowerShell is not installed for this account in PowerShell 7.' }
Write-Information -MessageData "  PnP.PowerShell $($pnp[0].Version): OK"
if (-not (Test-Path -LiteralPath $OutputFolder -PathType Container)) {
    $null = New-Item -Path $OutputFolder -ItemType Directory -WhatIf:$false
}
Write-Information -MessageData "  Report folder: $OutputFolder"

#endregion Banner and preflight

#region Sign-in and hub list

Write-Section -Text 'Sign in (account with SharePoint Administrator active in PIM)'
Write-Information -MessageData "  Method: $AuthMethod"
if ($AuthMethod -eq 'DeviceLogin') {
    $adminToken = Invoke-DeviceCodeSignIn
    Connect-PnPOnline -Url $TenantAdminUrl -AccessToken $adminToken
    $script:AdminTokenUsed = $adminToken
    $claims = ConvertFrom-JwtPayload -Jwt $adminToken
    $signedIn = '(unknown - check the sign-in window)'
    foreach ($name in @('upn', 'unique_name', 'preferred_username')) {
        if ($claims.PSObject.Properties.Name -contains $name) { $signedIn = [string]$claims.$name; break }
    }
}
else {
    Connect-PnPOnline -Url $TenantAdminUrl -ClientId $ClientId -Interactive -ForceAuthentication
    $signedIn = Get-SignedInUpn
}
Write-Information -MessageData "  Signed in as: $signedIn (expected: $ExpectedAccount)"
if ($signedIn.StartsWith('(unknown')) {
    $answer = Read-Host -Prompt "Could not read the signed-in account. Did you sign in as $ExpectedAccount ? (Y/N)"
    if ($answer -notmatch '^(y|yes)$') {
        Disconnect-PnPOnline -ErrorAction SilentlyContinue
        throw 'Stopped before any tenant call: sign-in account not confirmed.'
    }
}
elseif ($signedIn.ToLowerInvariant() -ne $ExpectedAccount.ToLowerInvariant()) {
    Disconnect-PnPOnline -ErrorAction SilentlyContinue
    throw ("Stopped before any tenant call: signed in as $signedIn, not $ExpectedAccount. " +
        'Run again and sign in as that account in the InPrivate window (default -AuthMethod DeviceLogin). ' +
        'With -AuthMethod Interactive, Windows single sign-on uses the session account.')
}

try {
    $allHubs = @(Get-PnPHubSite)
}
catch {
    throw "Could not list hub sites as $signedIn. Listing hubs needs SharePoint Administrator: activate it in PIM (it can take a few minutes to apply), then run again. Underlying error: $($_.Exception.Message)"
}
Write-Information -MessageData "  Registered hub sites in the tenant: $($allHubs.Count)"

$hubs = @($allHubs)
if ($HubUrl.Count -gt 0) {
    $wantedHubs = @($HubUrl | ForEach-Object -Process { $_.TrimEnd('/').ToLowerInvariant() })
    $hubs = @($allHubs | Where-Object -FilterScript { $wantedHubs -contains ([string]$_.SiteUrl).TrimEnd('/').ToLowerInvariant() })
    $notHubs = @($wantedHubs | Where-Object -FilterScript {
            $u = $_
            @($hubs | Where-Object -FilterScript { ([string]$_.SiteUrl).TrimEnd('/').ToLowerInvariant() -eq $u }).Count -eq 0
        })
    if ($notHubs.Count -gt 0) { throw "Not a registered hub: $($notHubs -join ', ')" }
}
Write-Information -MessageData "  Hubs in this run: $($hubs.Count)"
if ($hubs.Count -eq 0) { throw 'No hubs to process.' }

#endregion Sign-in and hub list

#region Before state

$results = [System.Collections.Generic.List[object]]::new()
Write-Section -Text 'Before state'
$i = 0
foreach ($hub in $hubs) {
    $i++
    $url = ([string]$hub.SiteUrl).TrimEnd('/')
    Write-Progress -Activity 'Reading current site admins' -Status "$i of $($hubs.Count)" -PercentComplete ([int](100 * $i / $hubs.Count))
    if ($SkipVerify) {
        $before = @{ Readable = $false; Missing = @($accounts); Error = 'Skipped' }
    }
    else {
        $before = Get-MissingAccount -SiteUrl $url -Wanted $accounts
    }
    $results.Add([pscustomobject]@{
            HubUrl         = $url
            HubTitle       = [string]$hub.Title
            BeforeReadable = $before.Readable
            MissingBefore  = @($before.Missing).Count
            ToAdd          = @($before.Missing)
            Action         = ''
            Added          = 0
            Failed         = 0
            FailedAccounts = ''
            AfterReadable  = $false
            MissingAfter   = -1
            Error          = $before.Error
        })
}
Write-Progress -Activity 'Reading current site admins' -Completed

$readable = @($results | Where-Object -FilterScript { $_.BeforeReadable })
$complete = @($readable | Where-Object -FilterScript { $_.MissingBefore -eq 0 })
$needWork = @($results | Where-Object -FilterScript { $_.MissingBefore -gt 0 })
Write-Information -MessageData "  Hubs readable now by the signed-in account : $($readable.Count) of $($results.Count)"
Write-Information -MessageData "  Hubs where all $($accounts.Count) accounts are already admins : $($complete.Count)"
Write-Information -MessageData "  Hubs needing additions                      : $($needWork.Count)"
Write-Information -MessageData "  Account additions planned (upper bound)     : $(Get-Total -Rows $needWork -Property MissingBefore)"

#endregion Before state

#region Apply

if ($needWork.Count -eq 0) {
    Write-Information -MessageData 'Nothing to add: every hub already has all accounts as site admins.'
}
elseif ($WhatIfPreference) {
    Write-Information -MessageData 'WhatIf: no changes made.'
    foreach ($r in $needWork) { $r.Action = 'WhatIf' }
}
else {
    $question = "Add up to $($accounts.Count) service accounts as site collection admins on $($needWork.Count) hub(s), signed in as $signedIn ?"
    if (-not ($Force -or $PSCmdlet.ShouldContinue($question, 'Confirm hub site admin additions'))) {
        Write-Warning -Message 'Cancelled. No changes made.'
        foreach ($r in $needWork) { $r.Action = 'Cancelled' }
    }
    else {
        Write-Section -Text 'Adding'
        $i = 0
        foreach ($r in $needWork) {
            $i++
            Write-Progress -Activity 'Adding site admins' -Status "$i of $($needWork.Count)" -PercentComplete ([int](100 * $i / $needWork.Count))
            if (-not $PSCmdlet.ShouldProcess($r.HubUrl, "Add $($r.ToAdd.Count) site collection admin(s)")) { continue }
            Connect-PTCCAdminSession
            try {
                Set-PnPTenantSite -Identity $r.HubUrl -Owners $r.ToAdd
                $r.Action = 'Added (batch)'
                $r.Added = $r.ToAdd.Count
            }
            catch {
                $r.Action = 'Added (one by one after batch error)'
                $bad = [System.Collections.Generic.List[string]]::new()
                foreach ($a in $r.ToAdd) {
                    try {
                        Set-PnPTenantSite -Identity $r.HubUrl -Owners @($a)
                        $r.Added++
                    }
                    catch {
                        $bad.Add($a)
                        $r.Error = $_.Exception.Message
                    }
                }
                $r.Failed = $bad.Count
                $r.FailedAccounts = ($bad -join ';')
            }
        }
        Write-Progress -Activity 'Adding site admins' -Completed

        if (-not $SkipVerify) {
            Write-Section -Text 'After state'
            $i = 0
            foreach ($r in $needWork) {
                $i++
                Write-Progress -Activity 'Verifying site admins' -Status "$i of $($needWork.Count)" -PercentComplete ([int](100 * $i / $needWork.Count))
                $after = Get-MissingAccount -SiteUrl $r.HubUrl -Wanted $accounts
                $r.AfterReadable = $after.Readable
                $r.MissingAfter = if ($after.Readable) { @($after.Missing).Count } else { -1 }
                if (-not $after.Readable) { $r.Error = "Verify: $($after.Error)" }
            }
            Write-Progress -Activity 'Verifying site admins' -Completed
        }
    }
}

#endregion Apply

#region Report

$stamp = Get-Date -Format 'yyyyMMdd_HHmm'
$reportPath = Join-Path -Path $OutputFolder -ChildPath "HubServiceAccountAdmins_$stamp.csv"
$results |
    Select-Object -Property HubUrl, HubTitle, BeforeReadable, MissingBefore, Action, Added, Failed, FailedAccounts, AfterReadable, MissingAfter, Error |
    Export-Csv -LiteralPath $reportPath -Encoding utf8NoBOM -WhatIf:$false

$applied = @($results | Where-Object -FilterScript { $_.Action -like 'Added*' })
$verifiedOk = @($applied | Where-Object -FilterScript { $_.AfterReadable -and $_.MissingAfter -eq 0 })
$stillMissing = @($applied | Where-Object -FilterScript { $_.AfterReadable -and $_.MissingAfter -gt 0 })
$unverified = @($applied | Where-Object -FilterScript { -not $_.AfterReadable })
$withFailures = @($applied | Where-Object -FilterScript { $_.Failed -gt 0 })

Write-Section -Text 'Summary (counts only, safe to share)'
Write-Information -MessageData "  Hubs in run                        : $($results.Count)"
Write-Information -MessageData "  Already complete before            : $($complete.Count)"
Write-Information -MessageData "  Hubs changed                       : $($applied.Count)"
Write-Information -MessageData "  Account additions made             : $(Get-Total -Rows $applied -Property Added)"
Write-Information -MessageData "  Hubs with failed additions         : $($withFailures.Count)"
Write-Information -MessageData "  Verified complete after            : $($verifiedOk.Count)"
Write-Information -MessageData "  Verified but still missing some    : $($stillMissing.Count)"
Write-Information -MessageData "  Not verified (read failed/skipped) : $($unverified.Count)"
Write-Information -MessageData "  Report (local, has URLs): $reportPath"

Disconnect-PnPOnline -ErrorAction SilentlyContinue

if ($withFailures.Count -gt 0 -or $stillMissing.Count -gt 0) {
    Write-Warning -Message 'Some additions did not land. See FailedAccounts and Error in the report, then rerun: only the missing accounts are added again.'
    exit 1
}

# End of Script.
