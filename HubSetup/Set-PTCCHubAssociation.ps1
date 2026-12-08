#Requires -Version 7.0

<#
.SYNOPSIS
    Registers Intranet Child Hubs and hub-associates site collections to their Business Unit
    Root Hub or Intranet Child Hub, from a hub setup manifest. Also used for promoted site
    collections: pass the PromotedSites_HubSetup_Manifest.csv that Invoke-PTCCSubsitePromotion.ps1
    writes as -ManifestPath, with its own -CheckpointPath.

.DESCRIPTION
    Hub wiring only, run after a site collection's destination exists. No content is copied,
    no site collection is created, and ShareGate is not used.

      - Rows with IsHubItself = Y: the site IS an Intranet Child Hub. Registers it as a hub
        (Register-PnPHubSite, idempotent) and links it to its Root Hub with a true hub-to-hub
        association (Add-PnPHubToHubAssociation), not a plain site association.
      - Rows with IsHubItself = N: an ordinary site collection. Associates it to its hub
        (Add-PnPHubSiteAssociation).

    Readiness is checked live against the tenant (Get-PnPTenantSite) for each destination URL,
    not from the manifest's MigrationComplete column: hub association only needs the
    destination site collection to exist, not its content. Rows whose destination does not
    exist yet are skipped and reported as "not yet provisioned"; rerun once they are created.

    Client values (tenant, app ID, sign-in account, run-file prefix) come from the client
    profile given with -ProfilePath; a matching parameter overrides the profile.

.PARAMETER ProfilePath
    Client profile (.psd1) with the client's tenant, app ID and accounts. Any value passed as a
    parameter wins over the profile; a value missing from both stops the script before sign-in.

.PARAMETER ManifestPath
    Path to ParentSite_HubSetup_Manifest.csv. Required columns: BusinessUnitTab, NodeID,
    Tier, IsHubItself, SourceUrl, DestinationUrl, AssociatesToHubUrl, MigrationComplete,
    HubPickLowConfidence.

.PARAMETER TenantAdminUrl
    The SharePoint Online tenant admin URL, e.g. https://contoso-admin.sharepoint.com.
    Default: Tenant.AdminUrl from the profile.
    The signed-in account MUST hold the SharePoint Administrator (tenant-level) role --
    Site Collection Admin rights on destination sites are not sufficient and will fail
    with "Attempted to perform an unauthorized operation." Use the profile's admin account,
    not a migration service account that holds only Site Collection Admin rights.

.PARAMETER ClientId
    Entra ID App Registration Client ID used for the PnP.PowerShell connection. Required
    as of PnP PowerShell's September 2024 change, which retired the shared multi-tenant
    app and now requires -ClientId for -Interactive sign-in. Default: Tenant.ClientId from the
    profile, then the PNP_CLIENTID environment variable.

.PARAMETER CheckpointPath
    Path to the durable JSON checkpoint file. Defaults to a file beside the manifest.

.PARAMETER LogPath
    Folder for the run transcript and per-run results CSV. Defaults to a `Logs` folder
    beside the manifest.

.PARAMETER ForceReconnect
    Skip reusing any existing PnP.PowerShell connection and always prompt fresh. Use this
    when the wrong account was used previously -- e.g. a Site Collection Admin-only account
    instead of one holding the SharePoint Administrator role.

.PARAMETER AuthMethod
    How to authenticate when a fresh connection is needed:
      - DirectDeviceCode (default since 1.10.0): the script runs the Microsoft identity
        platform device code flow itself (POST /oauth2/v2.0/devicecode, then poll
        /oauth2/v2.0/token), opens an InPrivate Edge window at the verification URL, PRINTS
        THE CODE, waits for you to sign in there, and then connects PnP with
        Connect-PnPOnline -AccessToken. PnP's own sign-in is never called, so nothing cached
        in the Windows session (for example a migration server session) can be reused silently. The signed-in
        account is read from the returned ID token and must equal -ExpectedSignInAccount.
        The access token is refreshed automatically during long runs. Requires the app
        registration to allow public client flows (the same requirement as PnP's
        -DeviceLogin).
      - Interactive: Connect-PnPOnline -Interactive -ForceAuthentication. On a
        Windows-joined machine this goes through the native broker (WAM), which can
        silently complete sign-in via SSO using whichever account is already logged into
        Windows -- it may never show an account picker at all, even with
        -ForceAuthentication, and WAM tends to keep favoring the machine's own signed-in
        identity. If that happens, use DeviceLogin or Credential instead.
      - DeviceLogin (default since 1.9.0): Connect-PnPOnline -DeviceLogin, which prints a
        one-time code and a URL
        (https://microsoft.com/devicelogin) instead of opening anything locally. Open that
        URL in a DIFFERENT browser context with no cached sign-in for this machine's
        identity -- an incognito/private window, a different browser entirely, or even
        another device -- enter the code, and sign in explicitly as the target account
        there. Because it never touches the local WAM/SSO state, this is the most reliable
        way to guarantee a specific account is used regardless of what Windows itself is
        signed in as. (-UseWebLogin, an older alternative, was deprecated and removed from
        PnP.PowerShell 2.x -- it is not offered here because it will not exist on a current
        install.)
      - Credential: Connect-PnPOnline -Credentials, a plain username/password prompt (or
        pass -Credential to supply it non-interactively). Only works for accounts WITHOUT
        interactive MFA -- an MFA-enabled account fails this with a generic "Object
        reference not set to an instance of an object" error rather than a clear MFA
        message. Try DeviceLogin instead if that happens.

.PARAMETER Tenant
    Directory used for DirectDeviceCode sign-in (tenant GUID or a verified domain).
    Default: Tenant.Directory from the profile, else the domain part of
    -ExpectedSignInAccount (a verified domain of the tenant, because the account's UPN uses it).

.PARAMETER ExpectedSignInAccount
    Cloud account the PnP connection must be signed in as. Default: Accounts.AdminAccount
    from the profile. The Windows session can be any account; after connecting, the script
    reads the signed-in login name and stops -- after clearing any persisted PnP login -- if
    it is not this account or cannot be read. This keeps a cached token for the Windows
    session account from being used silently.

.PARAMETER Credential
    A PSCredential to use with -AuthMethod Credential, e.g. from Get-Credential or a secure
    vault. If omitted with -AuthMethod Credential, Connect-PnPOnline prompts for it.

.PARAMETER NoAutoBrowser
    With -AuthMethod DeviceLogin, skip automatically opening an InPrivate Edge window at
    https://microsoft.com/devicelogin and just print the code, so you can open it yourself
    (e.g. in a different browser, or on another device entirely). Use this if Edge is not
    the right browser for this, or msedge.exe is not on PATH and the auto-open fails anyway.

.PARAMETER IncludeLowConfidenceHubs
    By default, every row with HubPickLowConfidence = Y is skipped (reported separately)
    rather than registered or associated. Pass this switch only once those hub picks have
    been confirmed.

.PARAMETER Force
    Reprocess items the checkpoint already marks Completed.

.PARAMETER Version
    Prints the script version and exits.

.EXAMPLE
    & "$HOME\Documents\Migration\Set-PTCCHubAssociation.ps1" `
        -ProfilePath "$HOME\Documents\Migration\ClientProfile.psd1" `
        -ManifestPath "$HOME\Documents\Migration\ParentSite_HubSetup_Manifest.csv" `
        -ForceReconnect `
        -WhatIf

    Dry run with a forced fresh sign-in prompt (use this the first time, or any time the
    wrong account may have been used/cached previously): reports exactly what would be
    registered/associated for every row whose destination site collection currently exists
    in the tenant, with no changes made.

.EXAMPLE
    & "$HOME\Documents\Migration\Set-PTCCHubAssociation.ps1" `
        -ProfilePath "$HOME\Documents\Migration\ClientProfile.psd1" `
        -ManifestPath "$HOME\Documents\Migration\ParentSite_HubSetup_Manifest.csv"

    Live run against every row whose destination site collection currently exists.

.EXAMPLE
    & "$HOME\Documents\Migration\Set-PTCCHubAssociation.ps1" `
        -ProfilePath "$HOME\Documents\Migration\ClientProfile.psd1" `
        -ManifestPath "$HOME\Documents\Migration\PromotedSites_HubSetup_Manifest.csv" `
        -CheckpointPath "$HOME\Documents\Migration\PromotedSiteHubSetup.checkpoint.json" `
        -AuthMethod DeviceLogin `
        -WhatIf

    Dry run of hub association for promoted site collections, using the
    manifest Invoke-PTCCSubsitePromotion.ps1 writes and a separate checkpoint file.

.NOTES
    Script    : Set-PTCCHubAssociation.ps1
    Version   : 2.0.0
    Author    : Sidney Robin, ProteconCorp, LLC; assisted by ProteconCorp, LLC's commercially containerized AI
    Contact   : sidney.robin@protecontech.com
    Copyright : (c) 2026 ProteconCorp, LLC. All rights reserved.
    License   : Proprietary to ProteconCorp, LLC. Not for distribution without written
                authorization from ProteconCorp, LLC.

    Changelog
    2.0.0 (2026-12-04) Renamed from the earlier parent-site hub association script (ProteconCorp, LLC
                       naming) and made client-neutral: tenant, app ID, sign-in account and run-file
                       prefix come from the client profile (-ProfilePath) or the parameters.
                       -TenantAdminUrl is no longer mandatory when a profile supplies it; -ClientId
                       falls back to the profile, then to PNP_CLIENTID. New -Version. The default
                       checkpoint name keeps the profile ArtifactPrefix, so earlier checkpoints still
                       resume. Behaviour otherwise unchanged from 1.10.3.
    Earlier versions (1.x and older) were client-specific; their history is kept in the
    client project records, not in this script.

    Reference: https://pnp.github.io/powershell/cmdlets/Add-PnPHubToHubAssociation.html
.LINK
    https://pnp.github.io/powershell/cmdlets/Register-PnPHubSite.html
.LINK
    https://pnp.github.io/powershell/cmdlets/Add-PnPHubSiteAssociation.html
.LINK
    https://learn.microsoft.com/sharepoint/hub-to-hub-association
.LINK
    https://pnp.github.io/powershell/articles/authentication.html
#>
[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ManifestPath,

    [string]$ProfilePath,

    [ValidatePattern('^https://[a-z0-9-]+-admin\.sharepoint\.com/?$')]
    [string]$TenantAdminUrl,

    [Parameter()]
    [string]$ClientId,

    [ValidateSet('DirectDeviceCode', 'Interactive', 'DeviceLogin', 'Credential')]
    [string]$AuthMethod = 'DirectDeviceCode',

    [string]$Tenant,

    [ValidatePattern('^[^@\s]+@[^@\s]+$')]
    [string]$ExpectedSignInAccount,

    [PSCredential]$Credential,

    [switch]$NoAutoBrowser,

    [string]$CheckpointPath,

    [string]$LogPath,

    [switch]$ForceReconnect,

    [switch]$IncludeLowConfidenceHubs,

    [switch]$Force,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
   # Force visibility of any Write-Information/Write-Verbose output from called modules
   # (not just this script's own calls, which already pass -InformationAction Continue
   # explicitly) -- if PnP.PowerShell's DeviceLogin code message uses either stream
   # internally, $InformationPreference's PowerShell default of SilentlyContinue would hide
   # it with no error and no indication anything was suppressed.
$InformationPreference = 'Continue'

$ScriptVersion = '2.0.0'
if ($Version) {
    Write-Output -InputObject "Set-PTCCHubAssociation $ScriptVersion"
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
if (-not $ClientId) { $ClientId = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Tenant.ClientId' -Pattern '^[0-9a-fA-F-]{36}$' -Default $env:PNP_CLIENTID }
if (-not $ExpectedSignInAccount) { $ExpectedSignInAccount = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Accounts.AdminAccount' -ParameterName 'ExpectedSignInAccount' -Pattern '^[^@\s]+@[^@\s]+$' -Required }
if (-not $Tenant) { $Tenant = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Tenant.Directory' -Default ($ExpectedSignInAccount.Split('@')[1]) }
$script:ArtifactPrefix = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'ArtifactPrefix' -Default 'PTCC'
$script:ClientName = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'ClientName' -Default 'the client'

if ([string]::IsNullOrWhiteSpace($ClientId)) {
    throw "No Entra ID App Registration Client ID was supplied. Pass -ClientId explicitly, or set the PNP_CLIENTID environment variable, before connecting -- PnP PowerShell has required this for -Interactive sign-in since September 9, 2024 (shared multi-tenant app retired). See: https://pnp.github.io/powershell/articles/authentication.html"
}


$resolvedManifestPath = (Resolve-Path -LiteralPath $ManifestPath).ProviderPath
$manifestDir = Split-Path -Path $resolvedManifestPath -Parent
if (-not $LogPath) { $LogPath = Join-Path -Path $manifestDir -ChildPath 'Logs' }
if (-not $CheckpointPath) { $CheckpointPath = Join-Path -Path $manifestDir -ChildPath "$($script:ArtifactPrefix)ParentSiteHubSetup.checkpoint.json" }

if (-not (Test-Path -LiteralPath $LogPath)) {
    New-Item -Path $LogPath -ItemType Directory -Force | Out-Null
}

$runStamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$resultsCsvPath = Join-Path -Path $LogPath -ChildPath "$($script:ArtifactPrefix)ParentSiteHubSetup-Results-$runStamp.csv"
$transcriptPath = Join-Path -Path $LogPath -ChildPath "$($script:ArtifactPrefix)ParentSiteHubSetup-Transcript-$runStamp.log"

Start-Transcript -Path $transcriptPath -Append -WhatIf:$false -Confirm:$false | Out-Null

Write-Information "=== Set-PTCCHubAssociation v$ScriptVersion ===" -InformationAction Continue
Write-Information "Mode             : $(if ($WhatIfPreference) { 'WhatIf (dry run)' } else { 'LIVE' })" -InformationAction Continue
Write-Information "PowerShell       : $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition))" -InformationAction Continue
Write-Information "Manifest         : $resolvedManifestPath" -InformationAction Continue
Write-Information "IncludeLowConf.  : $($IncludeLowConfidenceHubs.IsPresent)" -InformationAction Continue
Write-Information "Force rerun      : $($Force.IsPresent)" -InformationAction Continue

#region Module bootstrap
$pnp = Get-Module -ListAvailable -Name PnP.PowerShell | Sort-Object Version -Descending | Select-Object -First 1
if (-not $pnp) {
    Write-Information "PnP.PowerShell not found -- installing for current user..." -InformationAction Continue
    Install-Module -Name PnP.PowerShell -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop -WhatIf:$false -Confirm:$false
}
Import-Module -Name PnP.PowerShell -ErrorAction Stop

   # --- Direct device code sign-in (bypasses PnP's own token acquisition) ---
   # Why: on a migration server under another service account's Windows session, Connect-PnPOnline
   # -DeviceLogin printed "Connected" without ever showing a code and the resulting connection was
   # not the admin account
   # (admin reads were unauthorized). Clearing PnP's persisted login did not change that.
   # Running the documented device code protocol directly means no cache in this Windows
   # session is consulted: the only way to get a token is to enter the printed code and
   # sign in. https://learn.microsoft.com/entra/identity-platform/v2-oauth2-device-code
$script:AuthState = $null

function ConvertFrom-JwtPayload {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param([Parameter(Mandatory)][string]$Jwt)
    $parts = $Jwt.Split('.')
    if ($parts.Count -lt 2) { throw 'ID token is not in JWT format.' }
    $payload = $parts[1].Replace('-', '+').Replace('_', '/')
    switch ($payload.Length % 4) {
        2 { $payload += '==' }
        3 { $payload += '=' }
    }
    $json = [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($payload))
    return ($json | ConvertFrom-Json)
}

function Get-SignInNameFromIdToken {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory)][string]$IdToken)
    $claims = ConvertFrom-JwtPayload -Jwt $IdToken
    foreach ($claim in @('preferred_username', 'upn', 'email')) {
        $prop = $claims.PSObject.Properties[$claim]
        if ($prop -and $prop.Value) { return [string]$prop.Value }
    }
    return ''
}

function Invoke-TokenEndpoint {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$TenantId,
        [Parameter(Mandatory)][hashtable]$Body
    )
    $statusCode = 0
    $response = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" `
        -Body $Body -ContentType 'application/x-www-form-urlencoded' -SkipHttpErrorCheck -StatusCodeVariable statusCode
    return [pscustomobject]@{ StatusCode = [int]$statusCode; Response = $response }
}

function Connect-PTCCDirectDeviceCode {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$AdminUrl,
        [Parameter(Mandatory)][string]$AppClientId,
        [Parameter(Mandatory)][string]$TenantId,
        [Parameter(Mandatory)][string]$ExpectedAccount,
        [switch]$NoBrowser
    )
    $adminHost = ([System.Uri]$AdminUrl).GetLeftPart([System.UriPartial]::Authority)
    $scope = "$adminHost/.default openid profile offline_access"

    $dcStatus = 0
    $dc = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/devicecode" `
        -Body @{ client_id = $AppClientId; scope = $scope } -ContentType 'application/x-www-form-urlencoded' `
        -SkipHttpErrorCheck -StatusCodeVariable dcStatus
    if ([int]$dcStatus -ne 200 -or -not $dc.PSObject.Properties['user_code']) {
        $err = if ($dc -and $dc.PSObject.Properties['error_description']) { $dc.error_description } else { "HTTP $dcStatus" }
        throw "Device code request failed: $err"
    }

    Write-Information '' -InformationAction Continue
    Write-Information '==================================================================' -InformationAction Continue
    Write-Information "  CODE: $($dc.user_code)" -InformationAction Continue
    Write-Information "  Enter it at $($dc.verification_uri) and sign in as $ExpectedAccount" -InformationAction Continue
    Write-Information "  (code expires in $([int]($dc.expires_in / 60)) minutes)" -InformationAction Continue
    Write-Information '==================================================================' -InformationAction Continue
    if (-not $NoBrowser) {
        try {
            Start-Process -FilePath 'msedge.exe' -ArgumentList '-inprivate', $dc.verification_uri -ErrorAction Stop -WhatIf:$false -Confirm:$false
            Write-Information 'Opened an InPrivate Edge window for the code.' -InformationAction Continue
        }
        catch {
            Write-Warning "Could not open InPrivate Edge ($($_.Exception.Message)) -- open $($dc.verification_uri) in a private window yourself."
        }
    }

    $interval = [int]$dc.interval
    $deadline = (Get-Date).AddSeconds([int]$dc.expires_in)
    $tokenResponse = $null
    while ((Get-Date) -lt $deadline) {
        Start-Sleep -Seconds $interval
        $result = Invoke-TokenEndpoint -TenantId $TenantId -Body @{
            grant_type  = 'urn:ietf:params:oauth:grant-type:device_code'
            client_id   = $AppClientId
            device_code = $dc.device_code
        }
        if ($result.StatusCode -eq 200) { $tokenResponse = $result.Response; break }
        $errorCode = if ($result.Response -and $result.Response.PSObject.Properties['error']) { [string]$result.Response.error } else { "HTTP $($result.StatusCode)" }
        switch ($errorCode) {
            'authorization_pending' { continue }
            'slow_down' { $interval += 5; continue }
            default {
                $detail = if ($result.Response -and $result.Response.PSObject.Properties['error_description']) { $result.Response.error_description } else { '' }
                throw "Sign-in did not complete ($errorCode). $detail"
            }
        }
    }
    if (-not $tokenResponse) { throw 'The device code expired before sign-in completed. Rerun and enter the new code.' }

    if (-not $tokenResponse.PSObject.Properties['id_token']) { throw 'Token response contained no ID token, so the signed-in account cannot be verified.' }
    $signedIn = Get-SignInNameFromIdToken -IdToken $tokenResponse.id_token
    if ($signedIn -ine $ExpectedAccount) {
        throw "Signed in as '$signedIn', expected '$ExpectedAccount'. Nothing was changed. Rerun and sign in as $ExpectedAccount in the InPrivate window."
    }

    $script:AuthState = @{
        AdminUrl     = $AdminUrl
        ClientId     = $AppClientId
        TenantId     = $TenantId
        Scope        = $scope
        AccessToken  = [string]$tokenResponse.access_token
        RefreshToken = if ($tokenResponse.PSObject.Properties['refresh_token']) { [string]$tokenResponse.refresh_token } else { '' }
        ExpiresOn    = (Get-Date).AddSeconds([int]$tokenResponse.expires_in)
        SignedInAs   = $signedIn
    }
    Connect-PnPOnline -Url $AdminUrl -AccessToken $script:AuthState.AccessToken -ErrorAction Stop
    return $signedIn
}

function Confirm-PTCCAccessToken {
    # Refreshes the access token when it is within 5 minutes of expiry and reconnects PnP.
    # No-op for the other auth methods (PnP manages those tokens itself).
    [CmdletBinding()]
    param()
    if ($null -eq $script:AuthState) { return }
    if (($script:AuthState.ExpiresOn - (Get-Date)).TotalMinutes -gt 5) { return }
    if (-not $script:AuthState.RefreshToken) {
        throw 'The access token is about to expire and no refresh token was issued. Rerun the script; completed rows are skipped by the checkpoint.'
    }
    $result = Invoke-TokenEndpoint -TenantId $script:AuthState.TenantId -Body @{
        grant_type    = 'refresh_token'
        client_id     = $script:AuthState.ClientId
        refresh_token = $script:AuthState.RefreshToken
        scope         = $script:AuthState.Scope
    }
    if ($result.StatusCode -ne 200) {
        $detail = if ($result.Response -and $result.Response.PSObject.Properties['error_description']) { $result.Response.error_description } else { "HTTP $($result.StatusCode)" }
        throw "Token refresh failed: $detail. Rerun the script; completed rows are skipped by the checkpoint."
    }
    $script:AuthState.AccessToken = [string]$result.Response.access_token
    if ($result.Response.PSObject.Properties['refresh_token']) { $script:AuthState.RefreshToken = [string]$result.Response.refresh_token }
    $script:AuthState.ExpiresOn = (Get-Date).AddSeconds([int]$result.Response.expires_in)
    Connect-PnPOnline -Url $script:AuthState.AdminUrl -AccessToken $script:AuthState.AccessToken -ErrorAction Stop
    Write-Verbose "Access token refreshed; valid until $($script:AuthState.ExpiresOn)."
}

function Write-PTCCTokenDiagnostic {
    # Diagnostic only (console/transcript, local): explains a tenant-admin "unauthorized"
    # after a successful DirectDeviceCode sign-in. Reads the access token's claims to show
    # (a) whether a SharePoint-capable admin role is present in THIS sign-in (wids) and
    # (b) which delegated SharePoint permissions the app received (scp). Microsoft notes
    # that tokens for APIs you do not own should not be relied on in program logic, so no
    # decision is made from these values -- the script stops either way. The token itself
    # is never printed.
    [CmdletBinding()]
    param()
    if ($null -eq $script:AuthState) {
        Write-Warning 'TOKEN DIAGNOSTIC: not available for PnP-managed sign-in methods.'
        return
    }
    try {
        $claims = ConvertFrom-JwtPayload -Jwt $script:AuthState.AccessToken
    }
    catch {
        Write-Warning "TOKEN DIAGNOSTIC: access token claims could not be read ($($_.Exception.Message))."
        return
    }
    $adminRoles = [ordered]@{
        '62e90394-69f5-4237-9190-012177145e10' = 'Global Administrator'
        'f28a1f50-f6e7-4571-818b-6a12f2af6b6c' = 'SharePoint Administrator'
        '99009c4a-3b3f-4957-82a9-9d35e12db77e' = 'SharePoint Advanced Management Administrator'
    }
    $aud = if ($claims.PSObject.Properties['aud']) { [string]$claims.aud } else { '(none)' }
    $scp = if ($claims.PSObject.Properties['scp']) { [string]$claims.scp } else { '(none)' }
    $widsPresent = [bool]$claims.PSObject.Properties['wids']
    $wids = if ($widsPresent) { @($claims.wids | ForEach-Object { [string]$_ }) } else { @() }
    $heldRoles = @($adminRoles.Keys | Where-Object { $_ -in $wids } | ForEach-Object { $adminRoles[$_] })

    Write-Warning "TOKEN DIAGNOSTIC: audience (aud)        : $aud"
    Write-Warning "TOKEN DIAGNOSTIC: delegated scopes (scp): $scp"
    if (-not $widsPresent) {
        Write-Warning 'TOKEN DIAGNOSTIC: directory roles (wids): claim not present in this token -- role cannot be confirmed from the token.'
    }
    elseif ($heldRoles.Count -eq 0) {
        Write-Warning 'TOKEN DIAGNOSTIC: directory roles (wids): NO SharePoint-capable admin role is active in this sign-in.'
        Write-Warning '  -> If the admin account is ELIGIBLE (Privileged Identity Management) rather than permanently assigned, activate SharePoint Administrator first, wait a few minutes, then rerun (a fresh code is needed). Otherwise the admin account does not hold the role.'
    }
    else {
        Write-Warning "TOKEN DIAGNOSTIC: directory roles (wids): active -> $($heldRoles -join ', ')"
    }
    if ($scp -notmatch '(^|\s)AllSites\.FullControl(\s|$)') {
        Write-Warning '  -> The app registration did not grant SharePoint AllSites.FullControl (delegated). Tenant administration through PnP is normally done with that permission; if the app lacks it, that alone can cause this error. An Entra admin would add and consent it on the app registration.'
    }
    elseif ($heldRoles.Count -gt 0) {
        Write-Warning '  -> Role and permission both look present. If the role was activated in the last few minutes, wait and rerun with a fresh code; otherwise confirm the admin account can open the SharePoint admin center (Active sites) in a browser.'
    }
}

   # Connection

   # Get-PnPTenantSite (used below for the live existence check) only works when the
   # active connection is actually pointed at the TENANT ADMIN site AND authenticated as an
   # account holding the SharePoint Administrator role. Two independent gaps let a wrong
   # identity slip through in earlier versions: (1) matching only the connection's URL, not
   # who is signed in -- a stale connection to the right URL but the wrong (Site Collection
   # Admin-only) account looked reusable; (2) even a fresh Connect-PnPOnline -Interactive
   # call can silently reuse a cached token via SSO without ever showing an account picker.
   # -ForceReconnect bypasses reuse entirely, and any real connect below always passes
   # -ForceAuthentication so a picker actually appears instead of silent SSO reuse.
$needsConnect = $true
if ($ForceReconnect) {
    Write-Information "ForceReconnect requested -- skipping any existing connection." -InformationAction Continue
}
else {
    try {
        $existingConn = Get-PnPConnection -ErrorAction Stop
        if ($existingConn.Url -and $existingConn.Url.TrimEnd('/') -ieq $TenantAdminUrl.TrimEnd('/')) {
            Write-Information "Reusing existing PnP.PowerShell connection to $($existingConn.Url)." -InformationAction Continue
            $needsConnect = $false
        }
        else {
            Write-Information "Existing PnP.PowerShell connection points at '$($existingConn.Url)', not the required tenant admin URL '$TenantAdminUrl' -- reconnecting." -InformationAction Continue
        }
    }
    catch {
        $needsConnect = $true
    }
}

if ($needsConnect) {
    Write-Information "Connecting to $TenantAdminUrl (ClientId: $ClientId, AuthMethod: $AuthMethod) -- choose the account with SharePoint Administrator rights (the admin account in the client profile)..." -InformationAction Continue
    switch ($AuthMethod) {
        'DirectDeviceCode' {
            try {
                $null = Connect-PTCCDirectDeviceCode -AdminUrl $TenantAdminUrl -AppClientId $ClientId -TenantId $Tenant -ExpectedAccount $ExpectedSignInAccount -NoBrowser:$NoAutoBrowser
            }
            catch {
                Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
                throw
            }
        }
        'Interactive' {
            Write-Information "Using -Interactive: on a Windows-joined machine this can silently complete via the native broker (WAM) using whichever account is already logged into Windows, with NO prompt shown. If no sign-in window appears here, rerun with -AuthMethod DeviceLogin or -AuthMethod Credential instead." -InformationAction Continue
            Connect-PnPOnline -Url $TenantAdminUrl -ClientId $ClientId -Interactive -ForceAuthentication
        }
        'DeviceLogin' {
               # -DeviceLogin has no -ForceAuthentication (that flag only exists on the
               # removed -UseWebLogin parameter set), so without an explicit cache-clear
               # first, Connect-PnPOnline can silently reuse a previously persisted token
               # instead of generating a fresh code -- which is exactly what happened on
               # the prior attempt (no code was ever printed). Clear it explicitly first.
            try {
                Disconnect-PnPOnline -ClearPersistedLogin -ErrorAction Stop -WhatIf:$false -Confirm:$false
            }
            catch {
                Write-Information "Disconnect-PnPOnline -ClearPersistedLogin found nothing to clear (expected on a first run) -- continuing." -InformationAction Continue
            }

            $deviceLoginUrl = 'https://microsoft.com/devicelogin'
            if (-not $NoAutoBrowser) {
                try {
                    Start-Process -FilePath 'msedge.exe' -ArgumentList '-inprivate', $deviceLoginUrl -ErrorAction Stop -WhatIf:$false -Confirm:$false
                    Write-Information "Opened an InPrivate Edge window at $deviceLoginUrl -- switch to it, enter the code printed below, and sign in as the target account (the admin account in the client profile). The InPrivate window has no cached sign-in, so it will not auto-complete as the wrong identity." -InformationAction Continue
                }
                catch {
                    Write-Warning "Could not automatically open an InPrivate Edge window ($($_.Exception.Message)) -- manually open $deviceLoginUrl in an incognito/private window instead, then enter the code printed below."
                }
            }
            else {
                Write-Information "A code will be printed below. Open $deviceLoginUrl in a DIFFERENT browser context with no cached sign-in for this machine's identity (incognito window, different browser, or another device), enter the code, and sign in as the target account there." -InformationAction Continue
            }

               # -Verbose in case this module version writes the device code message to
               # the verbose stream rather than host/information/warning.
            Connect-PnPOnline -Url $TenantAdminUrl -ClientId $ClientId -DeviceLogin -Verbose
        }
        'Credential' {
            if (-not $Credential) {
                $Credential = Get-Credential -Message "Enter credentials for the account with SharePoint Administrator rights (the admin account in the client profile)"
            }
            Connect-PnPOnline -Url $TenantAdminUrl -ClientId $ClientId -Credentials $Credential
        }
    }
}

   # Show which identity actually signed in. Register-PnPHubSite, Get-PnPHubSite,
   # Get-PnPTenantSite, and Add-PnPHubSiteAssociation/Add-PnPHubToHubAssociation all
   # require genuine SharePoint Administrator (tenant-level) rights -- Site Collection
   # Admin rights (the migration service accounts) are NOT sufficient and fail with "Attempted to
   # perform an unauthorized operation." Web.CurrentUser works on the admin site for any
   # signed-in account, so it is a reliable way to print who actually authenticated.
$who = '(unknown -- see sign-in prompt)'
if ($null -ne $script:AuthState) {
    $who = $script:AuthState.SignedInAs
}
else {
    try {
        $currentUser = Get-PnPProperty -ClientObject (Get-PnPWeb -ErrorAction Stop) -Property CurrentUser -ErrorAction Stop
        if ($currentUser -and $currentUser.PSObject.Properties['LoginName']) {
            $who = [string]$currentUser.LoginName
        }
    }
    catch {
        Write-Warning "Could not read the signed-in user from the admin site ($($_.Exception.Message))."
    }
}
Write-Information "Windows account  : $env:USERDOMAIN\$env:USERNAME (any account is fine)" -InformationAction Continue
Write-Information "Signed in as     : $who" -InformationAction Continue

   # Fail closed unless the CLOUD identity is the expected admin account. The Windows
   # session may legitimately be another account; the PnP connection must not be. A claims login name
   # looks like i:0#.f|membership|user@domain, so compare on the trailing UPN.
if ($who -notlike "*|$ExpectedSignInAccount" -and $who -ine $ExpectedSignInAccount) {
    try { Disconnect-PnPOnline -ClearPersistedLogin -ErrorAction Stop -WhatIf:$false -Confirm:$false } catch { Write-Verbose "Nothing to clear: $($_.Exception.Message)" }
    Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
    throw "Signed in as '$who', expected '$ExpectedSignInAccount'. Nothing was changed and the persisted PnP login was cleared. Close this PowerShell window, open a NEW one (in-process sign-in state survives within a window), and rerun with -ForceReconnect -AuthMethod DeviceLogin; enter the code in the InPrivate Edge window and sign in there as $ExpectedSignInAccount."
}

   # Preflight: Get-PnPHubSite is a tenant-administration call. If it is unauthorized, the
   # signed-in account lacks the SharePoint Administrator role, and every registration,
   # association, and existence check below would fail or be misreported. Fail closed here.
$registeredHubUrls = @()
try {
    $registeredHubUrls = @(Get-PnPHubSite -ErrorAction Stop | ForEach-Object { ([string]$_.SiteUrl).TrimEnd('/').ToLowerInvariant() })
}
catch {
    $preflightError = $_.Exception.Message
    Write-PTCCTokenDiagnostic
    Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
    throw "Preflight failed: Get-PnPHubSite returned '$preflightError' while signed in as '$who'. The sign-in itself worked; SharePoint refused a tenant-admin read for this sign-in. See the TOKEN DIAGNOSTIC lines above for which of the two causes applies (admin role not present in this sign-in, or the app's SharePoint permission is too narrow). Nothing was changed."
}
Write-Information "Registered hubs  : $($registeredHubUrls.Count) currently registered in the tenant" -InformationAction Continue
#endregion

#region Checkpoint helpers
function Get-Checkpoint {
    param([string]$Path)
    if (Test-Path -LiteralPath $Path) {
        try { return (Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json -AsHashtable) }
        catch {
            Write-Warning "Checkpoint at '$Path' failed to parse -- starting fresh in-memory checkpoint."
            return @{}
        }
    }
    return @{}
}
function Save-Checkpoint {
    # Checkpoint bookkeeping must happen regardless of the caller's -WhatIf state --
    # it is a record of what this run attempted, not a mutating action against SharePoint --
    # so every filesystem cmdlet here explicitly overrides the inherited $WhatIfPreference.
    param([Parameter(Mandatory)][hashtable]$Checkpoint, [Parameter(Mandatory)][string]$Path)
    $tempPath = "$Path.tmp"
    $Checkpoint | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $tempPath -Encoding UTF8 -WhatIf:$false -Confirm:$false
    if (Test-Path -LiteralPath $Path) { Copy-Item -LiteralPath $Path -Destination "$Path.previous" -Force -WhatIf:$false -Confirm:$false }
    Move-Item -LiteralPath $tempPath -Destination $Path -Force -WhatIf:$false -Confirm:$false
}
$checkpoint = Get-Checkpoint -Path $CheckpointPath
#endregion

#region Load and filter manifest
$allRows = Import-Csv -LiteralPath $resolvedManifestPath
$required = 'BusinessUnitTab', 'NodeID', 'Tier', 'IsHubItself', 'DestinationUrl',
            'AssociatesToHubUrl', 'MigrationComplete', 'HubPickLowConfidence'
foreach ($col in $required) {
    if (-not ($allRows | Get-Member -Name $col -MemberType NoteProperty)) {
        throw "Manifest is missing required column '$col'."
    }
}

   # @(...) wrapping is mandatory here: under Set-StrictMode -Version Latest, a
   # Where-Object (or foreach) that matches nothing returns $null rather than an empty
   # array, and $null.Count throws "The property 'Count' cannot be found on this object."
$lowConfidenceRows = @($allRows | Where-Object HubPickLowConfidence -eq 'Y')

   # Readiness gate: hub association only requires the DESTINATION SITE COLLECTION TO
   # EXIST -- it has nothing to do with whether its content migration has finished. The client's
   # site creation process provisions destinations ahead of content migration, so the
   # manifest's MigrationComplete column (content-copy status) is the wrong signal to gate
   # on here; it would needlessly hold back hub wiring on sites that already exist in SPO.
   # Check live existence instead (read-only, so this runs the same under -WhatIf or not),
   # skipping the lookup for anything the checkpoint already marked Completed.
Write-Information "Checking live existence of $($allRows.Count) destination site collections..." -InformationAction Continue
$existsCache = @{}
$checkCounter = 0
$checkedCount = 0
$firstErrorMessage = $null
foreach ($row in $allRows) {
    $checkCounter++
    $alreadyDone = ($checkpoint.ContainsKey($row.NodeID)) -and ($checkpoint[$row.NodeID].Status -eq 'Completed')
    if ($alreadyDone -and -not $Force) { continue }
    Confirm-PTCCAccessToken
    Write-Progress -Activity 'Checking destination existence' -Status "[$checkCounter/$($allRows.Count)] $($row.DestinationUrl)" -PercentComplete (($checkCounter / $allRows.Count) * 100)
    $checkedCount++
    try {
        Get-PnPTenantSite -Url $row.DestinationUrl -ErrorAction Stop | Out-Null
        $existsCache[$row.NodeID] = $true
    }
    catch {
        $existsCache[$row.NodeID] = $false
        if (-not $firstErrorMessage) { $firstErrorMessage = $_.Exception.Message }
    }
}
Write-Progress -Activity 'Checking destination existence' -Completed

   # Safety guard: if every single site checked comes back "not found," this is almost
   # certainly a connection/permission problem (wrong context, expired token, missing
   # SharePoint Tenant Administration access), not genuine 100% non-provisioning. Fail
   # loudly here rather than silently reporting "0 eligible" and letting that be mistaken
   # for real migration status, per this project's validation-honesty standard.
$falseCount = @($existsCache.Values | Where-Object { $_ -eq $false }).Count
if ($checkedCount -gt 0 -and $falseCount -eq $checkedCount) {
    Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
    throw "All $checkedCount destination site collections checked came back as not found. This is almost certainly a connection or permission problem rather than every site genuinely missing -- verify the connection has SharePoint Tenant Administration access and is pointed at $TenantAdminUrl, then retry. First underlying error captured: $firstErrorMessage"
}

$notYetProvisioned = @($allRows | Where-Object { $existsCache.ContainsKey($_.NodeID) -and -not $existsCache[$_.NodeID] })

$eligible = @(foreach ($row in $allRows) {
    $alreadyDone = ($checkpoint.ContainsKey($row.NodeID)) -and ($checkpoint[$row.NodeID].Status -eq 'Completed')
    if ($alreadyDone -and -not $Force) { continue }
    if (-not $existsCache[$row.NodeID]) { continue }
    $row
})

   # Hub rows first so a Tier 3 row never runs before its Intranet Child Hub is
   # registered. Sort-Object is stable, so manifest order is kept within each group.
$eligible = @($eligible | Sort-Object -Property @{ Expression = { if ($_.IsHubItself -eq 'Y') { 0 } else { 1 } } } -Stable)

   # Target hubs that will exist once this run's hub rows are processed: already
   # registered hubs, plus hub rows in this run that are not held back by the
   # low-confidence guard AND whose own target hub is itself available. Computed to a
   # fixed point, so a child hub whose root hub is missing is not counted (its row is
   # skipped as TargetHubNotRegistered), and neither are rows that point at that child
   # hub. Anything else cannot be associated to and is skipped up front.
$candidateHubRows = @($eligible | Where-Object {
        $_.IsHubItself -eq 'Y' -and ($_.HubPickLowConfidence -ne 'Y' -or $IncludeLowConfidenceHubs)
    })
$availableTargets = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
foreach ($url in $registeredHubUrls) { [void]$availableTargets.Add($url) }
do {
    $addedThisPass = 0
    foreach ($hubRow in $candidateHubRows) {
        $hubUrl = ([string]$hubRow.DestinationUrl).TrimEnd('/').ToLowerInvariant()
        $hubTarget = ([string]$hubRow.AssociatesToHubUrl).TrimEnd('/').ToLowerInvariant()
        if (-not $availableTargets.Contains($hubUrl) -and $availableTargets.Contains($hubTarget)) {
            [void]$availableTargets.Add($hubUrl)
            $addedThisPass++
        }
    }
} while ($addedThisPass -gt 0)
$missingTargets = @($eligible |
    Where-Object { $_.HubPickLowConfidence -ne 'Y' -or $IncludeLowConfidenceHubs } |
    ForEach-Object { ([string]$_.AssociatesToHubUrl).TrimEnd('/').ToLowerInvariant() } |
    Sort-Object -Unique |
    Where-Object { -not $availableTargets.Contains($_) })
if ($missingTargets.Count -gt 0) {
    Write-Warning "$($missingTargets.Count) target hub(s) are not registered and are not registered by this run -- rows pointing at them are skipped as TargetHubNotRegistered:"
    foreach ($missing in $missingTargets) {
        Write-Warning "  $missing"
    }
}

$contentPendingCount = @($eligible | Where-Object MigrationComplete -eq 'N').Count

Write-Information "Manifest rows total              : $($allRows.Count)" -InformationAction Continue
Write-Information "Destination not yet provisioned  : $($notYetProvisioned.Count) -- skipped, not an error; rerun once the destinations are created" -InformationAction Continue
Write-Information "Eligible for this run (exists)   : $($eligible.Count)" -InformationAction Continue
Write-Information "  of which content not yet migrated: $contentPendingCount (hub association does not require this -- proceeding anyway)" -InformationAction Continue
Write-Information "Low-confidence hub rows          : $($lowConfidenceRows.Count) (skipped unless -IncludeLowConfidenceHubs)" -InformationAction Continue

if ($eligible.Count -eq 0) {
    Write-Warning "No eligible rows for this run -- no destination site collections exist yet among unprocessed rows."
    Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
    return
}
#endregion

#region Per-item processing
$results = [System.Collections.Generic.List[pscustomobject]]::new()
$counter = 0

foreach ($item in $eligible) {
    $counter++
    Confirm-PTCCAccessToken
    $label = "[$counter/$($eligible.Count)] $($item.NodeID) ($($item.BusinessUnitTab)) Tier $($item.Tier)"
    Write-Progress -Activity 'Hub setup' -Status $label -PercentComplete (($counter / $eligible.Count) * 100)

    $resultRow = [pscustomobject]@{
        NodeID             = $item.NodeID
        BusinessUnitTab    = $item.BusinessUnitTab
        Tier               = $item.Tier
        IsHubItself        = $item.IsHubItself
        DestinationUrl     = $item.DestinationUrl
        AssociatesToHubUrl = $item.AssociatesToHubUrl
        RegisterHubStatus  = 'NotApplicable'
        AssociationStatus  = 'NotAttempted'
        OverallStatus      = 'NotAttempted'
        ErrorMessage       = ''
        Timestamp          = (Get-Date).ToString('o')
    }

    if ($item.HubPickLowConfidence -eq 'Y' -and -not $IncludeLowConfidenceHubs) {
        $resultRow.OverallStatus = 'SkippedLowConfidence'
        $results.Add($resultRow)
        continue
    }

    if (([string]$item.AssociatesToHubUrl).TrimEnd('/').ToLowerInvariant() -in $missingTargets) {
        $resultRow.OverallStatus = 'TargetHubNotRegistered'
        $resultRow.ErrorMessage = "Target hub $($item.AssociatesToHubUrl) is not a registered hub."
        $results.Add($resultRow)
        continue
    }

    $actionDesc = if ($item.IsHubItself -eq 'Y') {
        "Register as hub and link to $($item.AssociatesToHubUrl) (hub-to-hub)"
    } else {
        "Associate to hub $($item.AssociatesToHubUrl)"
    }
    if (-not $PSCmdlet.ShouldProcess($item.DestinationUrl, $actionDesc)) {
        $resultRow.OverallStatus = 'SkippedWhatIf'
        $results.Add($resultRow)
        continue
    }

    try {
        if ($item.IsHubItself -eq 'Y') {
               # Is it already a hub? Decide from the tenant's hub list (Get-PnPHubSite with
               # no -Identity, read at preflight), NOT from Get-PnPHubSite -Identity: on
               # 2026-10-29 that call returned an object without error for 38 intranet sites
               # that were not hubs, so 1.10.2 recorded them as AlreadyRegistered, skipped
               # Register-PnPHubSite, and every hub-to-hub link then failed with "Source site
               # collection needs to be a Hub site".
            $childKey = ([string]$item.DestinationUrl).TrimEnd('/').ToLowerInvariant()
            if ($registeredHubUrls -contains $childKey) {
                $resultRow.RegisterHubStatus = 'AlreadyRegistered'
            }
            else {
                Register-PnPHubSite -Site $item.DestinationUrl -ErrorAction Stop | Out-Null
                $resultRow.RegisterHubStatus = 'Registered'
                $registeredHubUrls = @($registeredHubUrls + $childKey)
            }

               # A just-registered hub can take a short time to be accepted as the source of
               # a hub-to-hub link. Retry only that specific refusal, a few times.
            $linkAttempt = 0
            while ($true) {
                $linkAttempt++
                try {
                    Add-PnPHubToHubAssociation -SourceUrl $item.DestinationUrl -TargetUrl $item.AssociatesToHubUrl -ErrorAction Stop
                    break
                }
                catch {
                    if ($linkAttempt -ge 6 -or $_.Exception.Message -notlike '*needs to be a Hub site*') { throw }
                    Write-Verbose "Hub-to-hub link for $($item.DestinationUrl) not accepted yet (attempt $linkAttempt); waiting 15 seconds."
                    Start-Sleep -Seconds 15
                }
            }

               # Verify: the child hub's ParentHubSiteId must now be the target hub's ID.
            $childHub = Get-PnPHubSite -Identity $item.DestinationUrl -ErrorAction Stop
            $targetHub = Get-PnPHubSite -Identity $item.AssociatesToHubUrl -ErrorAction Stop
            $parentProp = $childHub.PSObject.Properties['ParentHubSiteId']
            $targetIdProp = $targetHub.PSObject.Properties['ID']
            if (-not $parentProp -or -not $targetIdProp) {
                $resultRow.AssociationStatus = 'Unverified'
            }
            elseif ([string]$parentProp.Value -ieq [string]$targetIdProp.Value) {
                $resultRow.AssociationStatus = 'Completed'
            }
            else {
                throw "Add-PnPHubToHubAssociation returned without error but ParentHubSiteId is '$($parentProp.Value)', not the target hub ID '$($targetIdProp.Value)'."
            }
        }
        else {
            Add-PnPHubSiteAssociation -Site $item.DestinationUrl -HubSite $item.AssociatesToHubUrl -ErrorAction Stop

               # Verify through the tenant admin API. (Get-PnPSite has no -Identity
               # parameter -- it only returns the connected site -- so the 1.7.x check
               # would have thrown after every successful association.)
            $tenantSite = Get-PnPTenantSite -Identity $item.DestinationUrl -Detailed -ErrorAction Stop
            $targetHub = Get-PnPHubSite -Identity $item.AssociatesToHubUrl -ErrorAction Stop
            $hubIdProp = $tenantSite.PSObject.Properties['HubSiteId']
            $targetIdProp = $targetHub.PSObject.Properties['ID']
            if (-not $hubIdProp -or -not $targetIdProp) {
                $resultRow.AssociationStatus = 'Unverified'
            }
            elseif ([string]$hubIdProp.Value -ieq [string]$targetIdProp.Value) {
                $resultRow.AssociationStatus = 'Completed'
            }
            else {
                throw "Add-PnPHubSiteAssociation returned without error but the site's HubSiteId is '$($hubIdProp.Value)', not the target hub ID '$($targetIdProp.Value)'."
            }
        }

        $resultRow.OverallStatus = if ($resultRow.AssociationStatus -eq 'Unverified') { 'CompletedUnverified' } else { 'Completed' }
        $checkpoint[$item.NodeID] = @{ Status = 'Completed'; Timestamp = $resultRow.Timestamp; Verification = $resultRow.AssociationStatus }
    }
    catch {
        $resultRow.OverallStatus = 'Failed'
        $resultRow.ErrorMessage = $_.Exception.Message
        Write-Warning "$label FAILED: $($_.Exception.Message)"
        $checkpoint[$item.NodeID] = @{ Status = 'Failed'; Timestamp = $resultRow.Timestamp; ErrorMessage = $_.Exception.Message }
    }

    $results.Add($resultRow)
    Save-Checkpoint -Checkpoint $checkpoint -Path $CheckpointPath
}

Write-Progress -Activity 'Hub setup' -Completed
#endregion

#region Summary
$results | Export-Csv -LiteralPath $resultsCsvPath -NoTypeInformation -Encoding UTF8 -WhatIf:$false -Confirm:$false

Write-Information "" -InformationAction Continue
Write-Information "=== Run summary ===" -InformationAction Continue
foreach ($line in @($results | Group-Object OverallStatus | Select-Object Name, Count)) {
    Write-Information ("  {0,-24} {1}" -f $line.Name, $line.Count) -InformationAction Continue
}
Write-Information "Not yet provisioned (not in this run): $($notYetProvisioned.Count)" -InformationAction Continue
Write-Information "Results CSV : $resultsCsvPath" -InformationAction Continue
Write-Information "Checkpoint  : $CheckpointPath" -InformationAction Continue

$failedCount = @($results | Where-Object OverallStatus -eq 'Failed').Count
if ($failedCount -gt 0) {
    Write-Warning "$failedCount item(s) failed. Review ErrorMessage in $resultsCsvPath; a normal rerun (no -Force) will retry them."
}

Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
#endregion

# End of Script.
