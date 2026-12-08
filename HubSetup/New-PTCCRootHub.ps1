#Requires -Version 7.4

<#
.SYNOPSIS
    Creates the Business Unit Root Hub sites that do not exist yet and registers them as
    SharePoint hub sites. Sites that already exist are never created again or modified.

.DESCRIPTION
    Reads RootHub_Manifest.csv (the Root Hubs from the hub hierarchy workbook) and, for each
    row, discovers the live state first and changes only the delta:

      - Site does not exist and is not in the tenant recycle bin -> create it as a
        communication site (New-PnPSite -Type CommunicationSite -Wait), confirm it exists,
        register it as a hub (Register-PnPHubSite), confirm it is a hub.
      - Site exists and is already a hub          -> AlreadyHub, nothing done.
      - Site exists, not a hub, created by THIS script (in the ledger, e.g. a previous run
        created it but registration failed) -> register it only.
      - Site exists, not a hub, NOT created by this script -> ExistsNotHub, nothing done
        (pass -RegisterExisting to register it).
      - URL is in the tenant recycle bin          -> InRecycleBin, nothing done (a deleted
        site blocks the URL; restoring or purging it is a decision for the client).

    Rows flagged in the manifest as a test / non-BU namespace (TestNamespace column: "confirm a
    hub is warranted") are skipped unless -IncludeTestNamespaces.

    Sign-in uses the same direct device code flow as Set-PTCCHubAssociation.ps1:
    the code is printed, an InPrivate Edge window opens, the signed-in account is checked
    against -ExpectedSignInAccount from the ID token, and the token is refreshed during the
    run. A Get-PnPHubSite preflight fails closed if the account is not a SharePoint
    administrator in this sign-in.

    Every site this script creates is recorded in a durable ledger
    (RootHubs_Ledger.csv beside the manifest), replaced atomically with a .previous copy.

.PARAMETER ManifestPath
    Path to RootHub_Manifest.csv. Required columns: NodeID, BusinessUnitTab, Title, Url,
    TestNamespace.

.PARAMETER ProfilePath
    Client profile (.psd1) with the client's tenant, app ID and accounts. Any value passed as a
    parameter wins over the profile; a value missing from both stops the script before sign-in.

.PARAMETER TenantAdminUrl
    SharePoint Online admin center URL, e.g. https://contoso-admin.sharepoint.com.
    Default: Tenant.AdminUrl from the profile.

.PARAMETER ClientId
    Entra ID app registration (client) ID used for sign-in. Default: Tenant.ClientId from the profile.

.PARAMETER Owner
    Owner of each new site. Default: Accounts.SiteOwner from the profile, else the sign-in account.

.PARAMETER ExpectedSignInAccount
    Account that must be used at the sign-in prompt. Default: Accounts.AdminAccount from the profile.

.PARAMETER Tenant
    Directory for sign-in (GUID or verified domain). Default: Tenant.Directory from the profile,
    else the UPN domain of -ExpectedSignInAccount.

.PARAMETER LedgerPath
    Durable ledger of sites created by this script. Defaults beside the manifest.

.PARAMETER LogPath
    Folder for transcript and results CSV. Defaults to Logs beside the manifest.

.PARAMETER NodeId
    Restrict the run to these NodeIDs (pilot).

.PARAMETER MaxItems
    Cap on the number of rows processed.

.PARAMETER IncludeTestNamespaces
    Also create the Root Hubs the manifest flags as test / non-BU namespaces.

.PARAMETER Version
    Prints the script version and exits.

.PARAMETER RegisterExisting
    Register sites that already exist but are not hubs and were not created by this
    script. Off by default.

.PARAMETER NoAutoBrowser
    Do not open InPrivate Edge for the sign-in code.

.EXAMPLE
    & "$HOME\Documents\Migration\New-PTCCRootHub.ps1" `
        -ProfilePath "$HOME\Documents\Migration\ClientProfile.psd1" `
        -ManifestPath "$HOME\Documents\Migration\RootHub_Manifest.csv" `
        -WhatIf

    Dry run: discovers live state for every row and reports what would be created.

.EXAMPLE
    & "$HOME\Documents\Migration\New-PTCCRootHub.ps1" `
        -ProfilePath "$HOME\Documents\Migration\ClientProfile.psd1" `
        -ManifestPath "$HOME\Documents\Migration\RootHub_Manifest.csv" `
        -NodeId "IT-001", "HR-001"

    Live pilot for two Root Hubs.

.NOTES
    Script    : New-PTCCRootHub.ps1
    Version   : 2.0.0
    Author    : Sidney Robin, ProteconCorp, LLC; assisted by ProteconCorp, LLC's commercially containerized AI
    Contact   : sidney.robin@protecontech.com
    Copyright : (c) 2026 ProteconCorp, LLC. All rights reserved.
    License   : Proprietary to ProteconCorp, LLC. Not for distribution without written
                authorization from ProteconCorp, LLC.

    Changelog
    2.0.0 (2026-12-04) Renamed (ProteconCorp, LLC naming) and made client-neutral: tenant, app ID,
                       sign-in account, site owner and run-file prefix come from the client profile
                       (-ProfilePath) or the parameters; -TenantAdminUrl and -ClientId are no longer
                       mandatory when a profile supplies them. New -Version. Behaviour otherwise
                       unchanged from 1.0.0.
    Earlier versions (1.x and older) were client-specific; their history is kept in the
    client project records, not in this script.

    Reference: https://pnp.github.io/powershell/cmdlets/New-PnPSite.html
.LINK
    https://pnp.github.io/powershell/cmdlets/New-PnPSite.html
.LINK
    https://pnp.github.io/powershell/cmdlets/Register-PnPHubSite.html
.LINK
    https://learn.microsoft.com/entra/identity-platform/v2-oauth2-device-code
#>
[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ManifestPath,

    [string]$ProfilePath,

    [ValidatePattern('^https://[a-z0-9-]+-admin\.sharepoint\.com/?$')]
    [string]$TenantAdminUrl,

    [ValidatePattern('^[0-9a-fA-F-]{36}$')]
    [string]$ClientId,

    [ValidatePattern('^[^@\s]+@[^@\s]+$')]
    [string]$Owner,

    [ValidatePattern('^[^@\s]+@[^@\s]+$')]
    [string]$ExpectedSignInAccount,

    [string]$Tenant,

    [string]$LedgerPath,

    [string]$LogPath,

    [string[]]$NodeId,

    [ValidateRange(1, 1000)]
    [int]$MaxItems,

    [switch]$IncludeTestNamespaces,

    [switch]$RegisterExisting,

    [switch]$NoAutoBrowser,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$ScriptVersion = '2.0.0'
if ($Version) {
    Write-Output -InputObject "New-PTCCRootHub $ScriptVersion"
    return
}

#region Setup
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
if (-not $ClientId) { $ClientId = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Tenant.ClientId' -ParameterName 'ClientId' -Pattern '^[0-9a-fA-F-]{36}$' -Required }
if (-not $ExpectedSignInAccount) { $ExpectedSignInAccount = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Accounts.AdminAccount' -ParameterName 'ExpectedSignInAccount' -Pattern '^[^@\s]+@[^@\s]+$' -Required }
if (-not $Tenant) { $Tenant = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Tenant.Directory' -Default ($ExpectedSignInAccount.Split('@')[1]) }
$script:ArtifactPrefix = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'ArtifactPrefix' -Default 'PTCC'
$script:ClientName = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'ClientName' -Default 'the client'
if (-not $Owner) { $Owner = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Accounts.SiteOwner' -Pattern '^[^@\s]+@[^@\s]+$' -Default $ExpectedSignInAccount }
$resolvedManifestPath = (Resolve-Path -LiteralPath $ManifestPath).ProviderPath
$manifestDir = Split-Path -Path $resolvedManifestPath -Parent
if (-not $LedgerPath) { $LedgerPath = Join-Path -Path $manifestDir -ChildPath 'RootHubs_Ledger.csv' }
if (-not $LogPath) { $LogPath = Join-Path -Path $manifestDir -ChildPath 'Logs' }
if (-not (Test-Path -LiteralPath $LogPath -PathType Container)) {
    New-Item -Path $LogPath -ItemType Directory -Force -WhatIf:$false -Confirm:$false | Out-Null
}
$runStamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$resultsCsvPath = Join-Path -Path $LogPath -ChildPath "$($script:ArtifactPrefix)RootHub-Results-$runStamp.csv"
$transcriptPath = Join-Path -Path $LogPath -ChildPath "$($script:ArtifactPrefix)RootHub-Transcript-$runStamp.log"
Start-Transcript -Path $transcriptPath -Append -WhatIf:$false -Confirm:$false | Out-Null

Write-Information -MessageData "=== New-PTCCRootHub v$ScriptVersion ==="
Write-Information -MessageData "Mode             : $(if ($WhatIfPreference) { 'WhatIf (dry run) -- nothing is created or registered' } else { 'LIVE -- creates and registers missing Root Hubs' })"
Write-Information -MessageData "PowerShell       : $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition))"
Write-Information -MessageData "Windows account  : $env:USERDOMAIN\$env:USERNAME (any account is fine)"
Write-Information -MessageData "Manifest         : $resolvedManifestPath"
Write-Information -MessageData "Ledger           : $LedgerPath"
Write-Information -MessageData "Site owner       : $Owner"
Write-Information -MessageData "Test namespaces  : $(if ($IncludeTestNamespaces) { 'included' } else { 'skipped (TestNamespace rows)' })"
Write-Information -MessageData "RegisterExisting : $($RegisterExisting.IsPresent)"

if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
    Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
    throw 'PnP.PowerShell is not installed for this account. Run Set-PTCCHubAssociation.ps1 once (it installs it) or Install-Module PnP.PowerShell -Scope CurrentUser.'
}
Import-Module -Name PnP.PowerShell -ErrorAction Stop
#endregion

#region Sign-in helpers (from Set-PTCCHubAssociation.ps1 v1.10.2)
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

#endregion

#region Connect and preflight
try {
    $who = Connect-PTCCDirectDeviceCode -AdminUrl $TenantAdminUrl -AppClientId $ClientId -TenantId $Tenant -ExpectedAccount $ExpectedSignInAccount -NoBrowser:$NoAutoBrowser
}
catch {
    Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
    throw
}
Write-Information -MessageData "Signed in as     : $who"

$registeredHubUrls = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
try {
    foreach ($hub in @(Get-PnPHubSite -ErrorAction Stop)) {
        [void]$registeredHubUrls.Add(([string]$hub.SiteUrl).TrimEnd('/'))
    }
}
catch {
    $preflightError = $_.Exception.Message
    Write-PTCCTokenDiagnostic
    Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
    throw "Preflight failed: Get-PnPHubSite returned '$preflightError' while signed in as '$who'. Nothing was changed."
}
Write-Information -MessageData "Registered hubs  : $($registeredHubUrls.Count) in the tenant"

   # Deleted site collections hold their URL until purged; list them once.
$deletedUrls = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
try {
    foreach ($deleted in @(Get-PnPTenantDeletedSite -ErrorAction Stop)) {
        $urlProp = $deleted.PSObject.Properties['Url']
        if ($urlProp -and $urlProp.Value) { [void]$deletedUrls.Add(([string]$urlProp.Value).TrimEnd('/')) }
    }
}
catch {
    Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
    throw "Could not read the tenant recycle bin (Get-PnPTenantDeletedSite: $($_.Exception.Message)). Stopping rather than risk a create against a URL held by a deleted site."
}
Write-Information -MessageData "Recycle bin      : $($deletedUrls.Count) deleted site collection(s)"
#endregion

#region Manifest and ledger
$allRows = @(Import-Csv -LiteralPath $resolvedManifestPath)
foreach ($col in @('NodeID', 'BusinessUnitTab', 'Title', 'Url', 'TestNamespace')) {
    if ($allRows.Count -eq 0 -or $col -notin @($allRows[0].PSObject.Properties.Name)) {
        Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
        throw "Manifest is empty or missing column '$col'."
    }
}
$dupes = @($allRows | Group-Object -Property { $_.Url.TrimEnd('/').ToLowerInvariant() } | Where-Object -Property Count -GT -Value 1)
if ($dupes.Count -gt 0) {
    Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
    throw "Manifest has duplicate URLs: $(($dupes | ForEach-Object -MemberName Name) -join ', ')"
}
foreach ($row in $allRows) {
    if ($row.Url -notmatch '^https://[a-z0-9-]+\.sharepoint\.com/sites/[A-Za-z0-9_-]+$') {
        Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
        throw "Row $($row.NodeID): '$($row.Url)' is not a valid /sites/ URL."
    }
}

$ledgerColumns = @('NodeID', 'BusinessUnitTab', 'Title', 'Url', 'CreatedOn', 'CreatedBy', 'RegisteredOn', 'HubId', 'ScriptVersion')
$ledger = @{}
if (Test-Path -LiteralPath $LedgerPath -PathType Leaf) {
    foreach ($entry in @(Import-Csv -LiteralPath $LedgerPath)) { $ledger[$entry.Url.TrimEnd('/').ToLowerInvariant()] = $entry }
}

function Save-RootHubLedger {
    [CmdletBinding()]
    param()
    $tempPath = "$LedgerPath.tmp"
    @($ledger.Keys | Sort-Object | ForEach-Object { $ledger[$_] }) |
        Select-Object -Property $ledgerColumns |
        Export-Csv -LiteralPath $tempPath -NoTypeInformation -Encoding utf8 -WhatIf:$false -Confirm:$false
    if (Test-Path -LiteralPath $LedgerPath -PathType Leaf) {
        Copy-Item -LiteralPath $LedgerPath -Destination "$LedgerPath.previous" -Force -WhatIf:$false -Confirm:$false
    }
    Move-Item -LiteralPath $tempPath -Destination $LedgerPath -Force -WhatIf:$false -Confirm:$false
}

$work = @($allRows | Where-Object { -not $NodeId -or $_.NodeID -in $NodeId })
if ($MaxItems -and $work.Count -gt $MaxItems) { $work = @($work | Select-Object -First $MaxItems) }
Write-Information -MessageData "Manifest rows    : $($allRows.Count); in this run: $($work.Count)"
#endregion

#region Per-row processing
$results = [System.Collections.Generic.List[object]]::new()
$counter = 0
foreach ($row in $work) {
    $counter++
    Confirm-PTCCAccessToken
    $url = $row.Url.TrimEnd('/')
    $key = $url.ToLowerInvariant()
    Write-Progress -Activity 'Root Hubs' -Status "[$counter/$($work.Count)] $url" -PercentComplete (($counter / $work.Count) * 100)

    $result = [ordered]@{
        NodeID = $row.NodeID; BusinessUnitTab = $row.BusinessUnitTab; Title = $row.Title; Url = $url
        StateBefore = ''; Outcome = ''; HubId = ''; Message = ''; Timestamp = (Get-Date).ToString('o')
    }

    try {
        if ($row.TestNamespace -eq 'Y' -and -not $IncludeTestNamespaces) {
            $result.Outcome = 'SkippedTestNamespace'
            $result.Message = 'Workbook flags this as a test / non-BU namespace; pass -IncludeTestNamespaces once a hub is confirmed.'
        }
        else {
            # Discover live state.
            $exists = $false
            try {
                Get-PnPTenantSite -Identity $url -ErrorAction Stop | Out-Null
                $exists = $true
            }
            catch {
                if ($_.Exception.Message -notlike 'Cannot get site*') { throw "Existence check failed: $($_.Exception.Message)" }
            }
            $isHub = $registeredHubUrls.Contains($url)
            $ours = $ledger.ContainsKey($key)

            if ($exists -and $isHub) {
                $result.StateBefore = 'ExistsHub'
                $result.Outcome = 'AlreadyHub'
            }
            elseif (-not $exists -and $deletedUrls.Contains($url)) {
                $result.StateBefore = 'InRecycleBin'
                $result.Outcome = 'InRecycleBin'
                $result.Message = "A deleted site collection holds this URL. Restore or purge is a decision for $($script:ClientName); nothing done."
            }
            elseif ($exists -and -not $ours -and -not $RegisterExisting) {
                $result.StateBefore = 'ExistsNotHub'
                $result.Outcome = 'ExistsNotHub'
                $result.Message = 'Site exists, is not a hub, and was not created by this script. Not touched (use -RegisterExisting).'
            }
            else {
                $result.StateBefore = if ($exists) { 'ExistsNotHub' } else { 'Missing' }
                $action = if ($exists) { 'Register existing site as hub' } else { "Create communication site '$($row.Title)' (owner $Owner) and register it as a hub" }
                if (-not $PSCmdlet.ShouldProcess($url, $action)) {
                    $result.Outcome = if ($exists) { 'WouldRegister' } else { 'WouldCreateAndRegister' }
                }
                else {
                    if (-not $exists) {
                        New-PnPSite -Type CommunicationSite -Title $row.Title -Url $url -Owner $Owner -Wait -ErrorAction Stop | Out-Null
                        # Confirm the site is visible to the admin API before registering.
                        $visible = $false
                        foreach ($attempt in 1..6) {
                            try { Get-PnPTenantSite -Identity $url -ErrorAction Stop | Out-Null; $visible = $true; break }
                            catch { Start-Sleep -Seconds 10 }
                        }
                        if (-not $visible) { throw 'New-PnPSite returned but the site is not visible through Get-PnPTenantSite after 60 seconds.' }
                        $ledger[$key] = [pscustomobject][ordered]@{
                            NodeID = $row.NodeID; BusinessUnitTab = $row.BusinessUnitTab; Title = $row.Title; Url = $url
                            CreatedOn = (Get-Date).ToString('o'); CreatedBy = $who; RegisteredOn = ''; HubId = ''; ScriptVersion = $ScriptVersion
                        }
                        Save-RootHubLedger
                    }

                    Register-PnPHubSite -Site $url -ErrorAction Stop | Out-Null
                    $hub = Get-PnPHubSite -Identity $url -ErrorAction Stop
                    $idProp = $hub.PSObject.Properties['ID']
                    $hubId = if ($idProp -and $idProp.Value) { [string]$idProp.Value } else { '' }
                    if (-not $hubId) { throw 'Register-PnPHubSite returned but Get-PnPHubSite shows no hub ID.' }
                    [void]$registeredHubUrls.Add($url)
                    $result.HubId = $hubId
                    $result.Outcome = if ($exists) { 'Registered' } else { 'CreatedAndRegistered' }

                    if ($ledger.ContainsKey($key)) {
                        $ledger[$key].RegisteredOn = (Get-Date).ToString('o')
                        $ledger[$key].HubId = $hubId
                        Save-RootHubLedger
                    }
                }
            }
        }
    }
    catch {
        $result.Outcome = 'Failed'
        $result.Message = $_.Exception.Message
        Write-Warning "[$counter/$($work.Count)] $url FAILED: $($_.Exception.Message)"
    }

    Write-Information -MessageData ("[{0}/{1}] {2,-24} {3}" -f $counter, $work.Count, $result.Outcome, $url)
    $results.Add([pscustomobject]$result)
}
Write-Progress -Activity 'Root Hubs' -Completed
#endregion

#region Summary
$results | Export-Csv -LiteralPath $resultsCsvPath -NoTypeInformation -Encoding utf8 -WhatIf:$false -Confirm:$false
Write-Information -MessageData ''
Write-Information -MessageData '=== Run summary ==='
foreach ($group in @($results | Group-Object -Property Outcome | Sort-Object -Property Name)) {
    Write-Information -MessageData ("  {0,-24} {1}" -f $group.Name, $group.Count)
}
Write-Information -MessageData "Results CSV : $resultsCsvPath"
Write-Information -MessageData "Ledger      : $LedgerPath ($($ledger.Count) site(s) created by this script in total)"
$failed = @($results | Where-Object -Property Outcome -EQ -Value 'Failed')
if ($failed.Count -gt 0) {
    Write-Warning "$($failed.Count) row(s) failed. A normal rerun retries them; sites this script already created are registered, not created again."
}
elseif (-not $WhatIfPreference) {
    Write-Information -MessageData 'Next: rerun Set-PTCCHubAssociation.ps1 -WhatIf -- rows pointing at these Root Hubs are no longer skipped.'
}
Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
#endregion

# End of Script.
