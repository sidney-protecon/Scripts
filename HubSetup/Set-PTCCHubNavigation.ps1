#Requires -Version 7.4

<#
.SYNOPSIS
    Fills each hub's navigation bar with simple links to the sites that are actually
    associated with it, driven by the hub-setup manifests. Additive and idempotent: it
    only adds missing links and never removes or edits existing ones.

.DESCRIPTION
    For every hub named as AssociatesToHubUrl in the manifest(s), the script works out
    which manifest rows are LIVE members of that hub:
      - Intranet Child Hubs (IsHubItself = Y) whose ParentHubSiteId is this hub, and
      - ordinary sites returned by Get-PnPHubSiteChild for this hub.
    Rows that are not live members (low-confidence picks, sites under unregistered hubs,
    anything that failed association) get no link.

    Layout, kept deliberately simple:
      - Each linked Intranet Child Hub is a top-level link on its Root Hub's bar.
      - If a hub has -MaxFlatLinks or fewer member sites, each site is a top-level link
        (A to Z by title).
      - If it has more, the sites go A to Z under one top-level heading named -LabelTitle
        ("Sites" by default), so the bar stays short and the list opens as a drop-down.
    Link text is the site's current title (falls back to the last URL segment).

    Existing links are detected by URL (top level, plus the children of the heading) and
    from the script's own ledger, so reruns add nothing twice. Every link it adds is
    recorded in HubNavigation_Ledger.csv beside the first manifest, with its node ID, so a
    later clean-up can remove exactly what this script added.

    Sign-in is the same direct device code flow as the other PTCC scripts (the profile's
    admin account, verified from the ID token, admin preflight). Navigation is edited by
    connecting to each hub site with a SharePoint access token for the tenant's main host,
    minted from the same sign-in. The account must have edit rights on each hub site.

    Hub navigation is cached by SharePoint; new links can take a while to appear on every
    associated site.

    Title check (1.3.0). Every link the run sees (already on the bar, would be added, or
    added) gets TitleCheck (Match / Review), TitleFindings and TitleNote in the results
    CSV, the ledger and a separate TitleReview CSV, and each Review row is printed in the
    transcript. Nothing is renamed; the findings are for the site owners and the client:
      UrlFallback         the site title could not be read; the link uses the URL segment.
      Renamed             link text made unique because the title repeats on the hub.
      ExistingLinkDiffers the link on the bar reads differently (edited by hand).
      Formatting          leading/trailing spaces, or a leading dash or dot.
      GenericTitle        only generic words ("Home", "Intranet Portal").
      NoUrlMatch          no word in common with the URL, source URL or business unit,
                          e.g. a site whose own title was carried over from another site
                          on-prem.
      OtherBusinessUnit   (with NoUrlMatch) the title names another business unit.
    A -WhatIf run is a complete, read-only title audit of the links already in place.

    Nested-subsite link check (1.3.0, optional). With -PromotionManifestPath, the whole
    navigation tree (three levels, e.g. the "Organizations" drop-downs) of every hub in
    scope, plus every registered Intranet Child Hub, is read and any link pointing to a
    nested subsite in that file is reported as PointsToNestedSubsite with the URL it
    should point to after promotion. Report only; nothing is changed.

.PARAMETER ManifestPath
    One or more hub-setup manifests (ParentSite_HubSetup_Manifest_v2.csv, and later
    PromotedSites_HubSetup_Manifest.csv). Required columns: NodeID, IsHubItself,
    DestinationUrl, AssociatesToHubUrl.

.PARAMETER ProfilePath
    Client profile (.psd1) with the client's tenant, app ID and accounts. Any value passed as a
    parameter wins over the profile; a value missing from both stops the script before sign-in.
    Also supplies Hubs.TitleStopWords (client words the title check ignores).

.PARAMETER TenantAdminUrl
    SharePoint Online admin center URL. Default: Tenant.AdminUrl from the profile.

.PARAMETER ClientId
    Entra ID app registration (client) ID. Default: Tenant.ClientId from the profile.

.PARAMETER HubUrl
    Restrict the run to these hub URLs (pilot).

.PARAMETER MaxFlatLinks
    Hubs with this many member sites or fewer get flat top-level links; more go under
    the heading. Default 12.

.PARAMETER LabelTitle
    Heading used when a hub has more than -MaxFlatLinks member sites. Default "Sites".

.PARAMETER ExpectedSignInAccount
    Account that must be used at the sign-in prompt. Default: Accounts.AdminAccount from the profile.

.PARAMETER Tenant
    Directory for sign-in. Default: Tenant.Directory from the profile, else the UPN domain of
    -ExpectedSignInAccount.

.PARAMETER LedgerPath
    Ledger of links this script added. Defaults beside the first manifest.

.PARAMETER LogPath
    Folder for transcript and results CSV. Defaults to Logs beside the first manifest.

.PARAMETER PromotionManifestPath
    Optional. PromotedSubsite_Manifest.csv (NestedSpoUrl, DestinationUrl) or
    PromotedSubsites_Ledger.csv (NestedSpoUrl, NewSiteUrl). Turns on the nested-subsite
    link check described above.

.PARAMETER NoAutoBrowser
    Do not open InPrivate Edge for the sign-in code.

.PARAMETER Version
    Prints the script version and exits.

.EXAMPLE
    & "$HOME\Documents\Migration\Set-PTCCHubNavigation.ps1" `
        -ManifestPath "$HOME\Documents\Migration\ParentSite_HubSetup_Manifest_v2.csv" `
        -ProfilePath "$HOME\Documents\Migration\ClientProfile.psd1" `
        -WhatIf

    Dry run: shows, per hub, which links would be added.

.EXAMPLE
    & "$HOME\Documents\Migration\Set-PTCCHubNavigation.ps1" `
        -ManifestPath "$HOME\Documents\Migration\ParentSite_HubSetup_Manifest_v2.csv" `
        -ProfilePath "$HOME\Documents\Migration\ClientProfile.psd1" `
        -HubUrl "https://contoso.sharepoint.com/sites/HR-Hub"

    Live pilot on one Root Hub.

.EXAMPLE
    & "$HOME\Documents\Migration\Set-PTCCHubNavigation.ps1" `
        -ManifestPath "$HOME\Documents\Migration\ParentSite_HubSetup_Manifest_v2.csv" `
        -ProfilePath "$HOME\Documents\Migration\ClientProfile.psd1" `
        -PromotionManifestPath "$HOME\Documents\Migration\PromotedSubsite_Manifest.csv" `
        -WhatIf

    Read-only audit: title check of every link already on the hub bars, plus every link
    (any level) that points to a nested subsite planned for promotion.

.NOTES
    Script    : Set-PTCCHubNavigation.ps1
    Version   : 2.0.0
    Author    : Sidney Robin, ProteconCorp, LLC; assisted by ProteconCorp, LLC's commercially containerized AI
    Contact   : sidney.robin@protecontech.com
    Copyright : (c) 2026 ProteconCorp, LLC. All rights reserved.
    License   : Proprietary to ProteconCorp, LLC. Not for distribution without written
                authorization from ProteconCorp, LLC.

    Changelog
    2.0.0 (2026-12-04) Renamed (ProteconCorp, LLC naming) and made client-neutral: tenant, app ID,
                       sign-in account, run-file prefix and the client words ignored by the title
                       check (Hubs.TitleStopWords) come from the client profile (-ProfilePath) or the
                       parameters. -TenantAdminUrl and -ClientId are no longer mandatory when a
                       profile supplies them. New -Version. Behaviour otherwise unchanged from 1.3.0.
    Earlier versions (1.x and older) were client-specific; their history is kept in the
    client project records, not in this script.

    Reference: https://pnp.github.io/powershell/cmdlets/Add-PnPNavigationNode.html
.LINK
    https://pnp.github.io/powershell/cmdlets/Add-PnPNavigationNode.html
.LINK
    https://pnp.github.io/script-samples/spo-copy-hubsite-navigation/README.html
.LINK
    https://learn.microsoft.com/sharepoint/hub-to-hub-association
#>
[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateNotNullOrEmpty()]
    [string[]]$ManifestPath,

    [string]$ProfilePath,

    [ValidatePattern('^https://[a-z0-9-]+-admin\.sharepoint\.com/?$')]
    [string]$TenantAdminUrl,

    [ValidatePattern('^[0-9a-fA-F-]{36}$')]
    [string]$ClientId,

    [string[]]$HubUrl,

    [ValidateRange(1, 100)]
    [int]$MaxFlatLinks = 12,

    [ValidateNotNullOrEmpty()]
    [string]$LabelTitle = 'Sites',

    [ValidatePattern('^[^@\s]+@[^@\s]+$')]
    [string]$ExpectedSignInAccount,

    [string]$Tenant,

    [string]$LedgerPath,

    [string]$LogPath,

    [string]$PromotionManifestPath,

    [switch]$NoAutoBrowser,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$ScriptVersion = '2.0.0'
if ($Version) {
    Write-Output -InputObject "Set-PTCCHubNavigation $ScriptVersion"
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
$resolvedManifests = @(foreach ($path in $ManifestPath) {
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "Manifest not found: $path" }
        (Resolve-Path -LiteralPath $path).ProviderPath
    })
$baseDir = Split-Path -Path $resolvedManifests[0] -Parent
if (-not $LedgerPath) { $LedgerPath = Join-Path -Path $baseDir -ChildPath 'HubNavigation_Ledger.csv' }
if (-not $LogPath) { $LogPath = Join-Path -Path $baseDir -ChildPath 'Logs' }
if (-not (Test-Path -LiteralPath $LogPath -PathType Container)) {
    New-Item -Path $LogPath -ItemType Directory -Force -WhatIf:$false -Confirm:$false | Out-Null
}
$runStamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$resultsCsvPath = Join-Path -Path $LogPath -ChildPath "$($script:ArtifactPrefix)HubNavigation-Results-$runStamp.csv"
$transcriptPath = Join-Path -Path $LogPath -ChildPath "$($script:ArtifactPrefix)HubNavigation-Transcript-$runStamp.log"
Start-Transcript -Path $transcriptPath -Append -WhatIf:$false -Confirm:$false | Out-Null

$adminUri = [System.Uri]$TenantAdminUrl
$sharePointHost = "https://$($adminUri.Host.Replace('-admin.sharepoint.com', '.sharepoint.com'))"

Write-Information -MessageData "=== Set-PTCCHubNavigation v$ScriptVersion ==="
Write-Information -MessageData "Mode             : $(if ($WhatIfPreference) { 'WhatIf (dry run) -- no navigation is changed' } else { 'LIVE -- adds missing hub navigation links' })"
Write-Information -MessageData "PowerShell       : $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition))"
Write-Information -MessageData "Windows account  : $env:USERDOMAIN\$env:USERNAME (any account is fine)"
Write-Information -MessageData "Manifests        : $($resolvedManifests -join '; ')"
Write-Information -MessageData "Layout           : flat links up to $MaxFlatLinks sites, otherwise under '$LabelTitle'"
Write-Information -MessageData "Ledger           : $LedgerPath"

if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
    Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
    throw 'PnP.PowerShell is not installed for this account.'
}
Import-Module -Name PnP.PowerShell -ErrorAction Stop
#endregion

#region Sign-in helpers (from Set-PTCCHubAssociation.ps1 v1.10.3)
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

#region Hub-site token (tenant main host) and per-hub connection
$script:SiteAuth = $null

function Get-PTCCHubSiteConnection {
    # Mints (and refreshes when near expiry) an access token for the tenant's main
    # SharePoint host from the sign-in's refresh token, then returns a PnP connection to
    # the given hub site. The admin connection stays the default connection.
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$SiteUrl)
    $needToken = ($null -eq $script:SiteAuth) -or (($script:SiteAuth.ExpiresOn - (Get-Date)).TotalMinutes -lt 5)
    if ($needToken) {
        if (-not $script:AuthState.RefreshToken) { throw 'No refresh token was issued; cannot obtain a token for the hub sites.' }
        $result = Invoke-TokenEndpoint -TenantId $script:AuthState.TenantId -Body @{
            grant_type    = 'refresh_token'
            client_id     = $script:AuthState.ClientId
            refresh_token = $script:AuthState.RefreshToken
            scope         = "$sharePointHost/.default offline_access"
        }
        if ($result.StatusCode -ne 200) {
            $detail = if ($result.Response -and $result.Response.PSObject.Properties['error_description']) { $result.Response.error_description } else { "HTTP $($result.StatusCode)" }
            throw "Could not obtain a token for $sharePointHost : $detail"
        }
        if ($result.Response.PSObject.Properties['refresh_token']) { $script:AuthState.RefreshToken = [string]$result.Response.refresh_token }
        $script:SiteAuth = @{
            AccessToken = [string]$result.Response.access_token
            ExpiresOn   = (Get-Date).AddSeconds([int]$result.Response.expires_in)
        }
    }
    return (Connect-PnPOnline -Url $SiteUrl -AccessToken $script:SiteAuth.AccessToken -ReturnConnection -ErrorAction Stop)
}

function Get-PTCCNodeId {
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowNull()][object]$Node)
    if ($null -eq $Node) { return '' }
    $idProp = $Node.PSObject.Properties['Id']
    if ($idProp -and $null -ne $idProp.Value) { return [string]$idProp.Value }
    return ''
}

function Get-PTCCUrlKey {
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowEmptyString()][string]$Url)
    return ([string]$Url).Trim().TrimEnd('/').ToLowerInvariant()
}
#endregion

#region Title check (shared rules; same wording in every report)
# Words that say nothing about which site this is. They are ignored when comparing a
# title with its URL, and a title made only of them is reported as generic.
$script:TitleGenericWords = @(
    'sharepoint', 'portal', 'portals', 'site', 'sites', 'team', 'teams', 'home', 'intranet',
    'legacy', 'the', 'and', 'of', 'for', 'apps', 'app', 'application', 'applications',
    'document', 'documents', 'library', 'libraries', 'web', 'page', 'pages', 'main',
    'com', 'https', 'http'
)
# Client and portal names from the client profile are ignored the same way.
$script:TitleGenericWords += @(Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Hubs.TitleStopWords' -Default @() | ForEach-Object -Process { ([string]$_).ToLowerInvariant() })

function ConvertTo-PTCCTitleToken {
    <#
    .SYNOPSIS
        Splits a title, URL or label into lower-case word tokens (camelCase split,
        two characters or more).
    #>
    [CmdletBinding()]
    [OutputType([string[]])]
    param([AllowNull()][AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return [string[]]@() }
    $spaced = [regex]::Replace($Text, '([a-z])([A-Z])', '$1 $2')
    $tokens = @($spaced.ToLowerInvariant() -split '[^a-z0-9]+' | Where-Object { $_.Length -ge 2 })
    return [string[]]$tokens
}

function Test-PTCCTokenOverlap {
    <#
    .SYNOPSIS
        True when any token on one side equals, or is a prefix of, a token on the other
        side (tokens are two characters or more): "pm" matches "pmo", "qa" "qadocs".
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [AllowEmptyCollection()][string[]]$Left = @(),
        [AllowEmptyCollection()][string[]]$Right = @()
    )
    foreach ($a in $Left) {
        foreach ($b in $Right) {
            if ($a -eq $b) { return $true }
            if ($a.StartsWith($b) -or $b.StartsWith($a)) { return $true }
        }
    }
    return $false
}

function Get-PTCCTitleFinding {
    <#
    .SYNOPSIS
        Checks the title users see against the site's URL, source URL and business unit.
        Returns zero or more findings ({Code; Note}). Read-only; changes nothing.
    .DESCRIPTION
        Formatting        leading/trailing spaces, or the title starts with a dash or dot.
        GenericTitle      nothing but generic words ("Home", "Intranet Portal").
        NoUrlMatch        no word in common with the URL, source URL or business unit,
                          e.g. a site titled after a different site.
        OtherBusinessUnit (with NoUrlMatch) the title names another business unit's code.
    #>
    [CmdletBinding()]
    [OutputType([object[]])]
    param(
        [AllowNull()][AllowEmptyString()][string]$Title,
        [AllowNull()][AllowEmptyString()][string]$Url,
        [AllowNull()][AllowEmptyString()][string]$SourceUrl,
        [AllowNull()][AllowEmptyString()][string]$BusinessUnit,
        [AllowNull()][AllowEmptyString()][string]$OwnCode,
        [AllowEmptyCollection()][string[]]$KnownCode = @()
    )
    $findings = [System.Collections.Generic.List[object]]::new()
    if ([string]::IsNullOrEmpty($Title)) { return [object[]]@() }

    $trimmed = $Title.Trim()
    if ($Title -ne $trimmed -or $trimmed -match '^[-_.]') {
        $findings.Add([pscustomobject]@{ Code = 'Formatting'; Note = "Title '$Title' has leading or trailing spaces or starts with a dash or dot." })
    }

    $titleTokens = @(ConvertTo-PTCCTitleToken -Text $trimmed)
    $titleWords = @($titleTokens | Where-Object { $_ -notin $script:TitleGenericWords })
    if ($titleWords.Count -eq 0) {
        $findings.Add([pscustomobject]@{ Code = 'GenericTitle'; Note = "Title '$trimmed' is generic, so users cannot tell this site apart from others." })
        return [object[]]$findings.ToArray()
    }

    $urlText = ''
    if ($Url) { $urlText = (([string]$Url).TrimEnd('/') -split '/')[-1] }
    $sourceText = ''
    if ($SourceUrl) { $sourceText = ([string]$SourceUrl) -replace '^[a-zA-Z]+://', '' }
    $urlTokens = @(@(ConvertTo-PTCCTitleToken -Text $urlText) + @(ConvertTo-PTCCTitleToken -Text $sourceText) + @(ConvertTo-PTCCTitleToken -Text $BusinessUnit))
    $urlWords = @($urlTokens | Where-Object { $_ -notin $script:TitleGenericWords })
    if ($urlWords.Count -eq 0) { $urlWords = $urlTokens }

    if (-not (Test-PTCCTokenOverlap -Left $titleWords -Right $urlWords)) {
        $findings.Add([pscustomobject]@{ Code = 'NoUrlMatch'; Note = "Title '$trimmed' shares no word with the URL ($urlText) or business unit. It is the site's own title (carried over from on-prem), not one the script set." })
        $own = ([string]$OwnCode).ToLowerInvariant()
        $others = @($titleWords | Where-Object { $_ -in $KnownCode -and $_ -ne $own -and $_ -notin $urlTokens } | Select-Object -Unique)
        if ($others.Count -gt 0) {
            $findings.Add([pscustomobject]@{ Code = 'OtherBusinessUnit'; Note = "Title names another business unit ($(($others | ForEach-Object { $_.ToUpperInvariant() }) -join ', '))." })
        }
    }
    return [object[]]$findings.ToArray()
}

function ConvertTo-PTCCTitleCheck {
    <#
    .SYNOPSIS
        Folds findings into the three report columns: TitleCheck (Match / Review /
        NotRead), TitleFindings (codes) and TitleNote (plain-language notes).
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [AllowEmptyCollection()][object[]]$Finding = @(),
        [switch]$NotRead
    )
    $all = @($Finding | Where-Object { $null -ne $_ })
    $check = 'Match'
    if ($NotRead) { $check = 'NotRead' }
    elseif ($all.Count -gt 0) { $check = 'Review' }
    return [pscustomobject]@{
        TitleCheck    = $check
        TitleFindings = (@($all | ForEach-Object { $_.Code }) -join '; ')
        TitleNote     = (@($all | ForEach-Object { $_.Note }) -join ' ')
    }
}
#endregion

#region Report rows, navigation reading and promotion targets (1.3.0)
function Get-PTCCRowValue {
    # Strict-mode-safe read of an optional manifest column.
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [AllowNull()][object]$Row,
        [Parameter(Mandatory)][string]$Name
    )
    if ($null -eq $Row) { return '' }
    $prop = $Row.PSObject.Properties[$Name]
    if ($null -eq $prop -or $null -eq $prop.Value) { return '' }
    return [string]$prop.Value
}

function Get-PTCCHubCode {
    # Business-unit code from a hub URL: /sites/HR-Hub -> hr.
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowEmptyString()][string]$Url)
    $leaf = (([string]$Url).TrimEnd('/') -split '/')[-1]
    return ($leaf -replace '-hub$', '').ToLowerInvariant()
}

function Get-PTCCAbsoluteUrlKey {
    # Navigation nodes can hold server-relative or encoded URLs; compare on one form.
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowEmptyString()][string]$Url)
    $value = ([string]$Url).Trim()
    if ($value.StartsWith('/')) { $value = $sharePointHost + $value }
    try { $value = [System.Uri]::UnescapeDataString($value) } catch { Write-Verbose "Could not decode '$value'." }
    $value = ($value -split '[?#]')[0]
    return Get-PTCCUrlKey -Url $value
}

function Get-PTCCNavigationFlat {
    # Reads the top navigation bar as a flat list. Children are read for the -LabelTitle
    # heading always (as in 1.2.x) and for every node when -Deep (three levels).
    # Read-only.
    [CmdletBinding()]
    [OutputType([object[]])]
    param(
        [Parameter(Mandatory)][object]$Connection,
        [Parameter(Mandatory)][string]$LabelTitle,
        [switch]$Deep
    )
    $flat = [System.Collections.Generic.List[object]]::new()
    $addNode = {
        param($node, $depth, $path)
        $urlProp = $node.PSObject.Properties['Url']
        $idProp = $node.PSObject.Properties['Id']
        $flat.Add([pscustomobject]@{
                Title = [string]$node.Title
                Url   = $(if ($urlProp -and $urlProp.Value) { [string]$urlProp.Value } else { '' })
                Id    = $(if ($idProp -and $null -ne $idProp.Value) { [string]$idProp.Value } else { '' })
                RawId = $(if ($idProp) { $idProp.Value } else { $null })
                Depth = $depth
                Path  = $path
            })
    }
    $readChildren = {
        param($id)
        try {
            $full = Get-PnPNavigationNode -Id $id -Connection $Connection -ErrorAction Stop
            $childProp = $full.PSObject.Properties['Children']
            if ($childProp -and $childProp.Value) { return @($childProp.Value) }
        }
        catch { Write-Verbose "Could not read children of navigation node ${id}: $($_.Exception.Message)" }
        return @()
    }
    foreach ($top in @(Get-PnPNavigationNode -Location TopNavigationBar -Connection $Connection -ErrorAction Stop)) {
        & $addNode $top 0 ''
        if (-not $Deep -and [string]$top.Title -ne $LabelTitle) { continue }
        foreach ($child in @(& $readChildren $top.Id)) {
            & $addNode $child 1 ([string]$top.Title)
            if (-not $Deep) { continue }
            foreach ($grandChild in @(& $readChildren $child.Id)) {
                & $addNode $grandChild 2 ("{0} > {1}" -f $top.Title, $child.Title)
            }
        }
    }
    return [object[]]$flat.ToArray()
}

function ConvertTo-PTCCNavResultRow {
    # One results row. Every row has the same columns, so Export-Csv keeps them all.
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [string]$HubUrl = '',
        [string]$LinkUrl = '',
        [string]$Title = '',
        [string]$Placement = '',
        [Parameter(Mandatory)][string]$Outcome,
        [string]$NodeId = '',
        [string]$Message = '',
        [AllowNull()][object]$Member
    )
    $check = $null
    if ($null -ne $Member) { $check = $Member.Check }
    return [pscustomobject][ordered]@{
        HubUrl        = $HubUrl
        LinkUrl       = $LinkUrl
        Title         = $Title
        Placement     = $Placement
        Outcome       = $Outcome
        NodeId        = $NodeId
        Message       = $Message
        SiteTitle     = $(if ($null -ne $Member) { [string]$Member.SiteTitle } else { '' })
        OnBarTitle    = $(if ($null -ne $Member -and $Member.PSObject.Properties['OnBar']) { [string]$Member.OnBar } else { '' })
        TitleCheck    = $(if ($null -ne $check) { $check.TitleCheck } else { '' })
        TitleFindings = $(if ($null -ne $check) { $check.TitleFindings } else { '' })
        TitleNote     = $(if ($null -ne $check) { $check.TitleNote } else { '' })
    }
}

function ConvertTo-PTCCLedgerRow {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)][string]$HubUrl,
        [Parameter(Mandatory)][string]$LinkUrl,
        [Parameter(Mandatory)][string]$Title,
        [string]$NodeId = '',
        [string]$ParentNodeId = '',
        [AllowNull()][object]$Member
    )
    $check = $null
    if ($null -ne $Member) { $check = $Member.Check }
    return [pscustomobject][ordered]@{
        HubUrl        = $HubUrl
        LinkUrl       = $LinkUrl
        Title         = $Title
        NodeId        = $NodeId
        ParentNodeId  = $ParentNodeId
        AddedOn       = (Get-Date).ToString('o')
        ScriptVersion = $ScriptVersion
        SiteTitle     = $(if ($null -ne $Member) { [string]$Member.SiteTitle } else { '' })
        TitleCheck    = $(if ($null -ne $check) { $check.TitleCheck } else { '' })
        TitleFindings = $(if ($null -ne $check) { $check.TitleFindings } else { '' })
        TitleNote     = $(if ($null -ne $check) { $check.TitleNote } else { '' })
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

$hubsByUrl = @{}
try {
    foreach ($hub in @(Get-PnPHubSite -ErrorAction Stop)) {
        $idProp = $hub.PSObject.Properties['ID']
        $parentProp = $hub.PSObject.Properties['ParentHubSiteId']
        $hubsByUrl[(Get-PTCCUrlKey -Url $hub.SiteUrl)] = [pscustomobject]@{
            Url      = ([string]$hub.SiteUrl).TrimEnd('/')
            Id       = if ($idProp) { [string]$idProp.Value } else { '' }
            ParentId = if ($parentProp) { [string]$parentProp.Value } else { '' }
        }
    }
}
catch {
    $preflightError = $_.Exception.Message
    Write-PTCCTokenDiagnostic
    Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
    throw "Preflight failed: Get-PnPHubSite returned '$preflightError' while signed in as '$who'. Nothing was changed."
}
Write-Information -MessageData "Registered hubs  : $($hubsByUrl.Count)"
#endregion

#region Manifests -> intended members per hub
$rows = [System.Collections.Generic.List[object]]::new()
foreach ($path in $resolvedManifests) {
    $data = @(Import-Csv -LiteralPath $path)
    foreach ($col in @('NodeID', 'IsHubItself', 'DestinationUrl', 'AssociatesToHubUrl')) {
        if ($data.Count -eq 0 -or $col -notin @($data[0].PSObject.Properties.Name)) {
            Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
            throw "Manifest '$path' is empty or missing column '$col'."
        }
    }
    foreach ($row in $data) { $rows.Add($row) }
}
$byHub = @{}
foreach ($row in $rows) {
    $hubKey = Get-PTCCUrlKey -Url $row.AssociatesToHubUrl
    if (-not $byHub.ContainsKey($hubKey)) { $byHub[$hubKey] = [System.Collections.Generic.List[object]]::new() }
    $byHub[$hubKey].Add($row)
}
$hubKeys = @($byHub.Keys | Where-Object { $hubsByUrl.ContainsKey($_) } | Sort-Object)

# Business-unit codes (hub URL without '-Hub') for the title check.
$knownCodes = @($rows | ForEach-Object { Get-PTCCHubCode -Url $_.AssociatesToHubUrl } | Where-Object { $_ -and $_ -notin $script:TitleGenericWords } | Sort-Object -Unique)

# Optional: nested subsites planned for (or done by) promotion, for the link check.
$nestedTargets = @()
if ($PromotionManifestPath) {
    if (-not (Test-Path -LiteralPath $PromotionManifestPath -PathType Leaf)) {
        Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
        throw "Promotion manifest not found: $PromotionManifestPath"
    }
    $promotionRows = @(Import-Csv -LiteralPath $PromotionManifestPath)
    $promotionColumns = @()
    if ($promotionRows.Count -gt 0) { $promotionColumns = @($promotionRows[0].PSObject.Properties.Name) }
    $targetColumn = $(if ('NewSiteUrl' -in $promotionColumns) { 'NewSiteUrl' } elseif ('DestinationUrl' -in $promotionColumns) { 'DestinationUrl' } else { '' })
    if ($promotionRows.Count -eq 0 -or 'NestedSpoUrl' -notin $promotionColumns -or -not $targetColumn) {
        Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
        throw "Promotion manifest '$PromotionManifestPath' is empty or lacks NestedSpoUrl and DestinationUrl/NewSiteUrl. Use PromotedSubsite_Manifest.csv or PromotedSubsites_Ledger.csv."
    }
    $nestedTargets = @($promotionRows | Where-Object { $_.NestedSpoUrl } | ForEach-Object {
            [pscustomobject]@{
                NestedKey = Get-PTCCAbsoluteUrlKey -Url $_.NestedSpoUrl
                NestedUrl = $_.NestedSpoUrl
                TargetUrl = [string]$_.$targetColumn
                NodeId    = Get-PTCCRowValue -Row $_ -Name 'NodeID'
            }
        } | Sort-Object -Property { $_.NestedKey.Length } -Descending)
    # The nested-subsite links sit on the Intranet Child Hubs, which may have no rows of
    # their own in these manifests; include every registered child hub in the scan.
    $childHubTargets = @($rows | Where-Object { $_.IsHubItself -eq 'Y' } | ForEach-Object { Get-PTCCUrlKey -Url $_.DestinationUrl } | Where-Object { $hubsByUrl.ContainsKey($_) })
    $hubKeys = @(@($hubKeys) + @($childHubTargets) | Sort-Object -Unique)
}
$notHubs = @($byHub.Keys | Where-Object { -not $hubsByUrl.ContainsKey($_) })
if ($HubUrl) {
    $wanted = @($HubUrl | ForEach-Object { Get-PTCCUrlKey -Url $_ })
    $hubKeys = @($hubKeys | Where-Object { $_ -in $wanted })
}
Write-Information -MessageData "Hubs in scope    : $($hubKeys.Count) (manifest targets that are not registered hubs: $($notHubs.Count), skipped)"
Write-Information -MessageData "Title check      : on (every link; Review rows go to the TitleReview CSV)"
Write-Information -MessageData "Nested-link check: $(if ($nestedTargets.Count -gt 0) { "on ($($nestedTargets.Count) nested subsite(s) from $PromotionManifestPath)" } else { 'off (no -PromotionManifestPath)' })"

$ledgerColumns = @('HubUrl', 'LinkUrl', 'Title', 'NodeId', 'ParentNodeId', 'AddedOn', 'ScriptVersion', 'SiteTitle', 'TitleCheck', 'TitleFindings', 'TitleNote')
$ledger = [System.Collections.Generic.List[object]]::new()
if (Test-Path -LiteralPath $LedgerPath -PathType Leaf) {
    foreach ($entry in @(Import-Csv -LiteralPath $LedgerPath)) { $ledger.Add($entry) }
}

function Save-HubNavLedger {
    [CmdletBinding()]
    param()
    $tempPath = "$LedgerPath.tmp"
    $ledger | Select-Object -Property $ledgerColumns |
        Export-Csv -LiteralPath $tempPath -NoTypeInformation -Encoding utf8 -WhatIf:$false -Confirm:$false
    if (Test-Path -LiteralPath $LedgerPath -PathType Leaf) {
        Copy-Item -LiteralPath $LedgerPath -Destination "$LedgerPath.previous" -Force -WhatIf:$false -Confirm:$false
    }
    Move-Item -LiteralPath $tempPath -Destination $LedgerPath -Force -WhatIf:$false -Confirm:$false
}
#endregion

#region Per-hub processing
$results = [System.Collections.Generic.List[object]]::new()
$titleCache = @{}
$counter = 0
foreach ($hubKey in $hubKeys) {
    $counter++
    Confirm-PTCCAccessToken
    $hub = $hubsByUrl[$hubKey]
    $hubCode = Get-PTCCHubCode -Url $hub.Url
    Write-Progress -Activity 'Hub navigation' -Status "[$counter/$($hubKeys.Count)] $($hub.Url)" -PercentComplete (($counter / $hubKeys.Count) * 100)
    $hubRows = @()
    if ($byHub.ContainsKey($hubKey)) { $hubRows = @($byHub[$hubKey]) }

    try {
        $members = [System.Collections.Generic.List[object]]::new()
        if ($hubRows.Count -gt 0) {
            # Live members of this hub.
            $liveChildren = @(Get-PnPHubSiteChild -Identity $hub.Url -ErrorAction Stop | ForEach-Object {
                    $value = $_
                    if ($value -is [string]) { Get-PTCCUrlKey -Url $value }
                    elseif ($value.PSObject.Properties['Url']) { Get-PTCCUrlKey -Url $value.Url }
                    elseif ($value.PSObject.Properties['SiteUrl']) { Get-PTCCUrlKey -Url $value.SiteUrl }
                })
            $childHubKeys = @($hubsByUrl.Keys | Where-Object { $hub.Id -and $hubsByUrl[$_].ParentId -ieq $hub.Id })

            foreach ($row in $hubRows) {
                $siteKey = Get-PTCCUrlKey -Url $row.DestinationUrl
                $isChildHub = $row.IsHubItself -eq 'Y'
                $live = if ($isChildHub) { $siteKey -in $childHubKeys } else { $siteKey -in $liveChildren }
                if (-not $live) {
                    $results.Add((ConvertTo-PTCCNavResultRow -HubUrl $hub.Url -LinkUrl $row.DestinationUrl -Outcome 'NotLiveMember' -Message 'Not currently associated with this hub; no link.'))
                    continue
                }
                if (-not $titleCache.ContainsKey($siteKey)) {
                    $title = ''
                    try {
                        $siteInfo = Get-PnPTenantSite -Identity $row.DestinationUrl -ErrorAction Stop
                        $titleProp = $siteInfo.PSObject.Properties['Title']
                        if ($titleProp -and $titleProp.Value) { $title = [string]$titleProp.Value }
                    }
                    catch { Write-Verbose "Title lookup failed for $($row.DestinationUrl): $($_.Exception.Message)" }
                    if ($title) { $titleCache[$siteKey] = [pscustomobject]@{ Title = $title; Source = 'Site' } }
                    else { $titleCache[$siteKey] = [pscustomobject]@{ Title = ($row.DestinationUrl.TrimEnd('/') -split '/')[-1]; Source = 'UrlFallback' } }
                }
                $members.Add([pscustomobject]@{
                        Url         = $row.DestinationUrl.TrimEnd('/')
                        Key         = $siteKey
                        Title       = $titleCache[$siteKey].Title
                        SiteTitle   = $titleCache[$siteKey].Title
                        TitleSource = $titleCache[$siteKey].Source
                        IsChildHub  = $isChildHub
                        SourceUrl   = Get-PTCCRowValue -Row $row -Name 'SourceUrl'
                        BusinessUnit = Get-PTCCRowValue -Row $row -Name 'BusinessUnitTab'
                        Check       = $null
                    })
            }
        }

        # Two sites with the same title on one bar are indistinguishable (seen in the
        # CONTROLS-Hub pilot: two links both titled "SmartForms"). Following the manual
        # fix made there ("SmartForms-DevForms"), every title that repeats within this hub
        # gets "-<Suffix>", where Suffix is the last hyphen-separated part of the URL's
        # final segment with its first letter capitalised:
        #   /sites/Controls-Apps-devforms -> "SmartForms-Devforms"
        #   /sites/Controls-Apps-forms    -> "SmartForms-Forms"
        # If that still repeats, the whole final URL segment is used instead.
        $dupTitles = @($members | Group-Object -Property Title | Where-Object -Property Count -GT -Value 1 | Select-Object -ExpandProperty Name)
        foreach ($m in $members) {
            if ($m.Title -notin $dupTitles) { continue }
            $leaf = ($m.Url -split '/')[-1]
            $part = ($leaf -split '-')[-1]
            if ($part.Length -gt 0) { $part = $part.Substring(0, 1).ToUpperInvariant() + $part.Substring(1) }
            $m.Title = "$($m.Title)-$part"
        }
        $stillDup = @($members | Group-Object -Property Title | Where-Object -Property Count -GT -Value 1 | Select-Object -ExpandProperty Name)
        foreach ($m in $members) {
            if ($m.Title -in $stillDup) {
                $baseTitle = $m.Title.Substring(0, $m.Title.LastIndexOf('-'))
                $m.Title = "$baseTitle-$(($m.Url -split '/')[-1])"
            }
        }

        $childHubLinks = @($members | Where-Object IsChildHub | Sort-Object -Property Title)
        $siteLinks = @($members | Where-Object { -not $_.IsChildHub } | Sort-Object -Property Title)
        $useLabel = $siteLinks.Count -gt $MaxFlatLinks

        if ($members.Count -eq 0 -and $nestedTargets.Count -eq 0) {
            Write-Information -MessageData ("[{0}/{1}] {2}: no live members, nothing to add" -f $counter, $hubKeys.Count, $hub.Url)
            continue
        }

        # Current navigation. Reading is read-only, so it also runs under -WhatIf. The
        # whole tree (three levels) is read only when -PromotionManifestPath is given.
        $navNodes = @()
        $hubConn = Get-PTCCHubSiteConnection -SiteUrl $hub.Url
        if ($hubConn) {
            $navNodes = @(Get-PTCCNavigationFlat -Connection $hubConn -LabelTitle $LabelTitle -Deep:($nestedTargets.Count -gt 0))
        }

        # Links that point at a nested subsite planned for (or done by) promotion.
        foreach ($node in $navNodes) {
            if (-not $node.Url) { continue }
            $nodeKey = Get-PTCCAbsoluteUrlKey -Url $node.Url
            foreach ($target in $nestedTargets) {
                if ($nodeKey -eq $target.NestedKey -or $nodeKey.StartsWith($target.NestedKey + '/')) {
                    $results.Add((ConvertTo-PTCCNavResultRow -HubUrl $hub.Url -LinkUrl $node.Url -Title $node.Title -Placement $node.Path -Outcome 'PointsToNestedSubsite' -NodeId $node.Id -Message "Points to the nested copy $($target.NestedUrl) ($($target.NodeId)). Repoint it to $($target.TargetUrl) once promoted, before the nested copy is deleted. Not changed by this script."))
                    break
                }
            }
        }

        if ($members.Count -eq 0) {
            Write-Information -MessageData ("[{0}/{1}] {2}: no live members; navigation checked for nested-subsite links only" -f $counter, $hubKeys.Count, $hub.Url)
            continue
        }

        # Existing links: top level and children of the heading (as in 1.2.x), plus our ledger.
        $existing = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        $existingTitle = @{}
        foreach ($entry in @($ledger | Where-Object { (Get-PTCCUrlKey -Url $_.HubUrl) -eq $hubKey })) { [void]$existing.Add((Get-PTCCUrlKey -Url $entry.LinkUrl)) }
        $labelNodeId = $null
        foreach ($node in $navNodes) {
            if ($node.Depth -eq 0 -and [string]$node.Title -eq $LabelTitle -and -not $labelNodeId) { $labelNodeId = $node.RawId }
            $inScope = ($node.Depth -eq 0) -or ($node.Depth -eq 1 -and $node.Path -eq $LabelTitle)
            if (-not $inScope -or -not $node.Url) { continue }
            $nodeKey = Get-PTCCUrlKey -Url $node.Url
            [void]$existing.Add($nodeKey)
            if (-not $existingTitle.ContainsKey($nodeKey)) { $existingTitle[$nodeKey] = [string]$node.Title }
        }

        # Title check for every member (what users see on the bar).
        foreach ($m in $members) {
            $onBar = ''
            if ($existingTitle.ContainsKey($m.Key)) { $onBar = $existingTitle[$m.Key] }
            $found = [System.Collections.Generic.List[object]]::new()
            if ($m.TitleSource -eq 'UrlFallback') {
                $found.Add([pscustomobject]@{ Code = 'UrlFallback'; Note = 'The site title could not be read, so the link uses the last URL segment.' })
            }
            if ($m.Title -cne $m.SiteTitle) {
                $found.Add([pscustomobject]@{ Code = 'Renamed'; Note = "Link text '$($m.Title)' was made unique because the site title '$($m.SiteTitle)' repeats on this hub." })
            }
            if ($onBar -and $onBar -cne $m.Title) {
                $found.Add([pscustomobject]@{ Code = 'ExistingLinkDiffers'; Note = "The link already on the bar reads '$onBar' (edited by hand or added earlier); the script never changes existing links." })
            }
            if ($m.TitleSource -ne 'UrlFallback') {
                foreach ($f in @(Get-PTCCTitleFinding -Title $m.SiteTitle -Url $m.Url -SourceUrl $m.SourceUrl -BusinessUnit $m.BusinessUnit -OwnCode $hubCode -KnownCode $knownCodes)) { $found.Add($f) }
            }
            $m.Check = ConvertTo-PTCCTitleCheck -Finding $found.ToArray()
            Add-Member -InputObject $m -NotePropertyName 'OnBar' -NotePropertyValue $onBar -Force
        }

        $toAddHubs = @($childHubLinks | Where-Object { -not $existing.Contains($_.Key) })
        $toAddSites = @($siteLinks | Where-Object { -not $existing.Contains($_.Key) })
        foreach ($m in @($members | Where-Object { $existing.Contains($_.Key) })) {
            $results.Add((ConvertTo-PTCCNavResultRow -HubUrl $hub.Url -LinkUrl $m.Url -Title $m.Title -Outcome 'AlreadyLinked' -Member $m))
        }

        $planText = "add $($toAddHubs.Count) child-hub link(s) and $($toAddSites.Count) site link(s)$(if ($useLabel) { " under '$LabelTitle'" } else { ' at top level' })"
        if (($toAddHubs.Count + $toAddSites.Count) -eq 0) {
            Write-Information -MessageData ("[{0}/{1}] {2}: up to date ({3} member(s))" -f $counter, $hubKeys.Count, $hub.Url, $members.Count)
            continue
        }
        if (-not $PSCmdlet.ShouldProcess($hub.Url, $planText)) {
            foreach ($m in $toAddHubs) { $results.Add((ConvertTo-PTCCNavResultRow -HubUrl $hub.Url -LinkUrl $m.Url -Title $m.Title -Placement 'TopLevel' -Outcome 'WouldAdd' -Message 'Child hub' -Member $m)) }
            foreach ($m in $toAddSites) { $results.Add((ConvertTo-PTCCNavResultRow -HubUrl $hub.Url -LinkUrl $m.Url -Title $m.Title -Placement $(if ($useLabel) { $LabelTitle } else { 'TopLevel' }) -Outcome 'WouldAdd' -Member $m)) }
            Write-Information -MessageData ("[{0}/{1}] {2}: would {3}" -f $counter, $hubKeys.Count, $hub.Url, $planText)
            continue
        }

        foreach ($m in $toAddHubs) {
            $node = Add-PnPNavigationNode -Location TopNavigationBar -Title $m.Title -Url $m.Url -External -Connection $hubConn -ErrorAction Stop
            $ledger.Add((ConvertTo-PTCCLedgerRow -HubUrl $hub.Url -LinkUrl $m.Url -Title $m.Title -NodeId (Get-PTCCNodeId -Node $node) -Member $m))
            $results.Add((ConvertTo-PTCCNavResultRow -HubUrl $hub.Url -LinkUrl $m.Url -Title $m.Title -Placement 'TopLevel' -Outcome 'Added' -NodeId (Get-PTCCNodeId -Node $node) -Message 'Child hub' -Member $m))
        }
        if ($toAddSites.Count -gt 0 -and $useLabel -and -not $labelNodeId) {
            $label = Add-PnPNavigationNode -Location TopNavigationBar -Title $LabelTitle -Url 'http://linkless.header/' -Connection $hubConn -ErrorAction Stop
            $labelNodeId = Get-PTCCNodeId -Node $label
            if (-not $labelNodeId) { throw "Created the '$LabelTitle' heading but could not read its node ID, so links cannot be placed under it." }
            $ledger.Add((ConvertTo-PTCCLedgerRow -HubUrl $hub.Url -LinkUrl 'http://linkless.header/' -Title $LabelTitle -NodeId (Get-PTCCNodeId -Node $label)))
        }
        foreach ($m in $toAddSites) {
            if ($useLabel) {
                $node = Add-PnPNavigationNode -Location TopNavigationBar -Title $m.Title -Url $m.Url -External -Parent ([int]$labelNodeId) -Connection $hubConn -ErrorAction Stop
            }
            else {
                $node = Add-PnPNavigationNode -Location TopNavigationBar -Title $m.Title -Url $m.Url -External -Connection $hubConn -ErrorAction Stop
            }
            $ledger.Add((ConvertTo-PTCCLedgerRow -HubUrl $hub.Url -LinkUrl $m.Url -Title $m.Title -NodeId (Get-PTCCNodeId -Node $node) -ParentNodeId $(if ($useLabel) { [string]$labelNodeId } else { '' }) -Member $m))
            $results.Add((ConvertTo-PTCCNavResultRow -HubUrl $hub.Url -LinkUrl $m.Url -Title $m.Title -Placement $(if ($useLabel) { $LabelTitle } else { 'TopLevel' }) -Outcome 'Added' -NodeId (Get-PTCCNodeId -Node $node) -Member $m))
        }
        Save-HubNavLedger
        Write-Information -MessageData ("[{0}/{1}] {2}: added {3} link(s)" -f $counter, $hubKeys.Count, $hub.Url, ($toAddHubs.Count + $toAddSites.Count))
    }
    catch {
        $failMessage = $_.Exception.Message
        if ($failMessage -like '*manipulating the navigational structure*' -or $failMessage -like '*An unexpected error occurred*') {
            $failMessage += ' -- This usually means the site uses managed (term store) navigation or blocks navigation edits through this API, which Add-PnPNavigationNode cannot work around. Add these links by hand on the site (or in its navigation term set); the script will not retry around it.'
        }
        $results.Add((ConvertTo-PTCCNavResultRow -HubUrl $hub.Url -Outcome 'Failed' -Message $failMessage))
        Write-Warning "[$counter/$($hubKeys.Count)] $($hub.Url) FAILED: $failMessage"
        if ($ledger.Count -gt 0 -and -not $WhatIfPreference) { Save-HubNavLedger }
    }
}
Write-Progress -Activity 'Hub navigation' -Completed
#endregion

#region Summary
$results | Export-Csv -LiteralPath $resultsCsvPath -NoTypeInformation -Encoding utf8 -WhatIf:$false -Confirm:$false
$linkRows = @($results | Where-Object { $_.Outcome -in @('AlreadyLinked', 'WouldAdd', 'Added') })
$reviewRows = @($linkRows | Where-Object { $_.TitleCheck -eq 'Review' })
$nestedRows = @($results | Where-Object -Property Outcome -EQ -Value 'PointsToNestedSubsite')
$reviewCsvPath = Join-Path -Path $LogPath -ChildPath "$($script:ArtifactPrefix)HubNavigation-TitleReview-$runStamp.csv"
@($reviewRows | Select-Object -Property HubUrl, LinkUrl, Title, SiteTitle, OnBarTitle, Outcome, TitleFindings, TitleNote) |
    Export-Csv -LiteralPath $reviewCsvPath -NoTypeInformation -Encoding utf8 -WhatIf:$false -Confirm:$false

Write-Information -MessageData ''
Write-Information -MessageData '=== Run summary (links) ==='
foreach ($group in @($results | Group-Object -Property Outcome | Sort-Object -Property Name)) {
    Write-Information -MessageData ("  {0,-22} {1}" -f $group.Name, $group.Count)
}
Write-Information -MessageData ''
Write-Information -MessageData '=== Title check (links on the bar or to be added) ==='
foreach ($group in @($linkRows | Group-Object -Property TitleCheck | Sort-Object -Property Name)) {
    Write-Information -MessageData ("  {0,-22} {1}" -f $group.Name, $group.Count)
}
foreach ($row in $reviewRows) {
    Write-Information -MessageData ("  REVIEW {0} -> {1} [{2}] {3}" -f ($row.HubUrl -split '/')[-1], $row.LinkUrl, $row.TitleFindings, $row.TitleNote)
}
if ($nestedRows.Count -gt 0) {
    Write-Information -MessageData ''
    Write-Warning "$($nestedRows.Count) navigation link(s) point to nested subsites planned for promotion. They are listed in the results CSV (Outcome PointsToNestedSubsite) and must be repointed before the nested copies are deleted."
    foreach ($row in $nestedRows) {
        Write-Information -MessageData ("  NESTED {0} | {1} | '{2}' -> {3}" -f ($row.HubUrl -split '/')[-1], $row.Placement, $row.Title, $row.LinkUrl)
    }
}
$failedHubs = @($results | Where-Object -Property Outcome -EQ -Value 'Failed')
Write-Information -MessageData "Results CSV : $resultsCsvPath"
Write-Information -MessageData "Title review: $reviewCsvPath ($($reviewRows.Count) link(s) to review)"
Write-Information -MessageData "Ledger      : $LedgerPath ($($ledger.Count) node(s) added by this script in total)"
if ($failedHubs.Count -gt 0) {
    Write-Warning "$($failedHubs.Count) hub(s) failed. A normal rerun retries them; links already added are skipped."
}
elseif (-not $WhatIfPreference) {
    Write-Information -MessageData 'Hub navigation is cached; new links may take a while to appear on every associated site.'
}
Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null
#endregion

# End of Script.
