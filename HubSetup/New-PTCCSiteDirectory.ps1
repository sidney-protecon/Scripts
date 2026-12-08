#Requires -Version 7.4

<#
.SYNOPSIS
    Creates or refreshes a modern site directory on each business unit's root hub: a
    "Site Directory" list holding every migrated site of the business unit, a modern page
    that shows it grouped by site collection, and one "Site directory" link on the hub
    bar. Driven by the migration records; additive and safe to rerun.

.DESCRIPTION
    Input is a SiteDirectory_Records_<date>.csv, generated from the hub hierarchy
    workbook (one row per migrated site: intranet hub, site collections, promoted sites
    and every subsite, with its root hub, address, old on-prem address, type, level,
    site collection and parent site). Since 1.1.0 promoted sites also carry the parent
    site they were promoted from and the address of the original nested copy in
    SharePoint Online (kept until the client approves its removal). Rows that are not migrated, missing, out of scope
    or blocked are not in the file.

    For every root hub in the file (or only those in -HubUrl) the script:

      1. Creates the list (-ListTitle, default "Site Directory", at Lists/SiteDirectory)
         and its columns if they are missing. Columns use internal names with the client
         profile's FieldPrefix so they never collide with existing ones.
      2. Upserts one item per record, keyed by <FieldPrefix>Key (Node ID or subsite number): adds
         missing items, updates items whose values changed, leaves identical ones alone.
         Items whose key is no longer in the records are reported as Stale; they are
         deleted only with -RemoveStale, and only if the script created them
         (<FieldPrefix>Source = "Migration records"). Items people add by hand are never touched.
      3. Creates the "By site" view (grouped by site collection, sorted by level then
         title) and makes it the default, if missing. An existing view that lacks the
         directory's columns (for example after an upgrade) gets them added.
      4. Creates the modern page SitePages/Site-directory.aspx with a short introduction
         and a List web part showing that view, and publishes it, if missing. An existing
         page is never edited.
      5. Adds one "Site directory" link to the hub bar (top navigation) if no link to the
         page exists yet. Existing links are never edited or removed.

    -WhatIf is a full dry run: it reads each hub and reports what would be created,
    added, updated or found stale, and changes nothing.

    Sign-in: the same direct device code flow as the other PTCC hub scripts (the admin
    account from the client profile by default, verified from the ID token), with a
    delegated token for the tenant's SharePoint host. No SharePoint Administrator role is
    needed; the account needs owner (full control) rights on each root hub.

    Visibility: people see the directory only if they can read the root hub. Root hubs
    created by New-PTCCRootHub.ps1 are owned by the profile's site owner; granting read
    access to the client's users is a separate, deliberate step and is not done by this
    script. Each item
    links to its site; users still need access to that site to open it.

    Outputs (beside the records file unless -LogPath): a transcript, a results CSV (one
    row per hub) and SiteDirectory_Ledger.csv recording the list, view, page and
    navigation node this script created on each hub, for a clean removal later.

.PARAMETER RecordsPath
    SiteDirectory_Records_<date>.csv. Required columns: RootHubUrl, BusinessUnit, Key,
    Title, Url, SiteType, Level, SiteGroup, ParentSite, SiteCollectionUrl, OnPremUrl,
    Status. Optional (1.1.0): PromotedFrom, PromotedFromUrl.

.PARAMETER ProfilePath
    Client profile (.psd1) with the client's tenant, app ID and accounts. Any value passed as a
    parameter wins over the profile; a value missing from both stops the script before sign-in.
    Also supplies FieldPrefix (internal column-name prefix).

.PARAMETER ClientId
    Entra ID app registration (client) ID used for the sign-in. Default: Tenant.ClientId from the profile.

.PARAMETER HubUrl
    Restrict the run to these root hub URLs (pilot).

.PARAMETER ExpectedSignInAccount
    Account that must be used at the sign-in prompt. Default: Accounts.AdminAccount from the profile.

.PARAMETER Tenant
    Directory for sign-in. Default: Tenant.Directory from the profile, else the UPN domain of
    -ExpectedSignInAccount.

.PARAMETER ListTitle
    Title of the directory list. Default "Site Directory".

.PARAMETER NavigationTitle
    Text of the hub-bar link. Default "Site directory".

.PARAMETER NoNavigationLink
    Do not add the hub-bar link.

.PARAMETER RemoveStale
    Delete items created by this script whose key is no longer in the records.

.PARAMETER LogPath
    Folder for transcript, results CSV and ledger. Default: Logs beside the records file.

.PARAMETER NoAutoBrowser
    Do not open InPrivate Edge for the sign-in code.

.PARAMETER Version
    Print the script version and exit.

.EXAMPLE
    & "$HOME\Documents\Migration\New-PTCCSiteDirectory.ps1" `
        -ProfilePath "$HOME\Documents\Migration\ClientProfile.psd1" `
        -RecordsPath "$HOME\Documents\Migration\SiteDirectory_Records_2026-11-10.csv" `
        -HubUrl "https://contoso.sharepoint.com/sites/HR-Hub" -WhatIf

    Dry run on one root hub: what would be created and how many items would be added.

.EXAMPLE
    & "$HOME\Documents\Migration\New-PTCCSiteDirectory.ps1" `
        -ProfilePath "$HOME\Documents\Migration\ClientProfile.psd1" `
        -RecordsPath "$HOME\Documents\Migration\SiteDirectory_Records_2026-11-10.csv" `
        -HubUrl "https://contoso.sharepoint.com/sites/HR-Hub"

    Live pilot on one root hub.

.EXAMPLE
    & "$HOME\Documents\Migration\New-PTCCSiteDirectory.ps1" `
        -ProfilePath "$HOME\Documents\Migration\ClientProfile.psd1" `
        -RecordsPath "$HOME\Documents\Migration\SiteDirectory_Records_2026-11-10.csv"

    Every root hub in the records. Rerun after the records change; only differences are
    written.

.NOTES
    Script    : New-PTCCSiteDirectory.ps1
    Version   : 2.0.1
    Author    : Sidney Robin, ProteconCorp, LLC; assisted by ProteconCorp, LLC's commercially containerized AI
    Contact   : sidney.robin@protecontech.com
    Copyright : (c) 2026 ProteconCorp, LLC. All rights reserved.
    License   : Proprietary to ProteconCorp, LLC. Not for distribution without written
                authorization from ProteconCorp, LLC.

    Changelog
    2.0.1 (2026-12-04) Analyzer fix: helper Set-PTCCFieldPrefix renamed ConvertTo-PTCCFieldPrefix
                       (it only builds a table; nothing is changed). No behaviour change.
    2.0.0 (2026-12-04) Renamed (ProteconCorp, LLC naming) and made client-neutral: tenant, sign-in
                       account, app ID and the column prefix come from the client profile
                       (-ProfilePath) or the parameters. The internal column names now use the
                       profile's FieldPrefix (default PTCC); set FieldPrefix to the prefix an existing
                       directory list already uses so reruns keep matching its columns. -ClientId is
                       no longer mandatory when a profile supplies it. Behaviour otherwise unchanged
                       from 1.1.1.
    Earlier versions (1.x and older) were client-specific; their history is kept in the
    client project records, not in this script.
.LINK
    https://pnp.github.io/powershell/cmdlets/Add-PnPPageWebPart.html
.LINK
    https://pnp.github.io/powershell/cmdlets/Add-PnPView.html
.LINK
    https://learn.microsoft.com/en-us/office365/servicedescriptions/sharepoint-online-service-description/sharepoint-online-limits
#>
[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateNotNullOrEmpty()]
    [string]$RecordsPath,

    [Parameter(ParameterSetName = 'Run')]
    [string]$ProfilePath,

    [Parameter(ParameterSetName = 'Run')]
    [ValidatePattern('^[0-9a-fA-F-]{36}$')]
    [string]$ClientId,

    [Parameter(ParameterSetName = 'Run')]
    [string[]]$HubUrl,

    [Parameter(ParameterSetName = 'Run')]
    [ValidatePattern('^[^@\s]+@[^@\s]+$')]
    [string]$ExpectedSignInAccount,

    [Parameter(ParameterSetName = 'Run')]
    [string]$Tenant,

    [Parameter(ParameterSetName = 'Run')]
    [ValidateNotNullOrEmpty()]
    [string]$ListTitle = 'Site Directory',

    [Parameter(ParameterSetName = 'Run')]
    [ValidateNotNullOrEmpty()]
    [string]$NavigationTitle = 'Site directory',

    [Parameter(ParameterSetName = 'Run')]
    [switch]$NoNavigationLink,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$RemoveStale,

    [Parameter(ParameterSetName = 'Run')]
    [string]$LogPath,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$NoAutoBrowser,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$ScriptVersion = '2.0.1'
if ($Version) {
    Write-Output -InputObject "New-PTCCSiteDirectory $ScriptVersion"
    exit 0
}

$ListUrl = 'Lists/SiteDirectory'
$ViewTitle = 'By site'
$PageName = 'Site-directory'
$SourceTag = 'Migration records'
$BatchSize = 500

#region Setup
$resolvedRecords = (Resolve-Path -LiteralPath $RecordsPath).ProviderPath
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
if (-not $ClientId) { $ClientId = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Tenant.ClientId' -ParameterName 'ClientId' -Pattern '^[0-9a-fA-F-]{36}$' -Required }
if (-not $ExpectedSignInAccount) { $ExpectedSignInAccount = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Accounts.AdminAccount' -ParameterName 'ExpectedSignInAccount' -Pattern '^[^@\s]+@[^@\s]+$' -Required }
if (-not $Tenant) { $Tenant = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Tenant.Directory' -Default ($ExpectedSignInAccount.Split('@')[1]) }
$script:ArtifactPrefix = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'ArtifactPrefix' -Default 'PTCC'
$script:ClientName = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'ClientName' -Default 'the client'
$script:FieldPrefix = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'FieldPrefix' -Pattern '^[A-Za-z][A-Za-z0-9]{1,9}$' -Default 'PTCC'

function ConvertTo-PTCCFieldPrefix {
    <# Puts the client's column-name prefix into the keys and values of a field table. #>
    [CmdletBinding()]
    [OutputType([System.Collections.Specialized.OrderedDictionary])]
    param([Parameter(Mandatory)][System.Collections.IDictionary]$Table)
    $out = [ordered]@{}
    foreach ($key in $Table.Keys) {
        $value = $Table[$key]
        if ($value -is [string]) { $value = $value.Replace('__FP__', $script:FieldPrefix) }
        $out[([string]$key).Replace('__FP__', $script:FieldPrefix)] = $value
    }
    return $out
}
$baseDir = Split-Path -Path $resolvedRecords -Parent
if (-not $LogPath) { $LogPath = Join-Path -Path $baseDir -ChildPath 'Logs' }
$LogPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($LogPath)
if (-not (Test-Path -LiteralPath $LogPath -PathType Container)) {
    New-Item -Path $LogPath -ItemType Directory -Force -WhatIf:$false -Confirm:$false | Out-Null
}
$ledgerPath = Join-Path -Path $LogPath -ChildPath 'SiteDirectory_Ledger.csv'
$runStamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$resultsCsvPath = Join-Path -Path $LogPath -ChildPath "$($script:ArtifactPrefix)SiteDirectory-Results-$runStamp.csv"
$transcriptPath = Join-Path -Path $LogPath -ChildPath "$($script:ArtifactPrefix)SiteDirectory-Transcript-$runStamp.log"
Start-Transcript -Path $transcriptPath -Append -WhatIf:$false -Confirm:$false | Out-Null
$transcriptOn = $true
$results = [System.Collections.Generic.List[object]]::new()
#endregion

try {
    #region Records
    $records = @(Import-Csv -LiteralPath $resolvedRecords)
    if ($records.Count -eq 0) { throw "Records file '$resolvedRecords' has no rows." }
    $required = @('RootHubUrl', 'BusinessUnit', 'Key', 'Title', 'Url', 'SiteType', 'Level', 'SiteGroup', 'ParentSite', 'SiteCollectionUrl', 'OnPremUrl', 'Status')
    $present = @($records[0].PSObject.Properties.Name)
    $missingCols = @($required | Where-Object { $_ -notin $present })
    if ($missingCols.Count -gt 0) { throw "Records file is missing column(s): $($missingCols -join ', ')." }
    $badUrl = @($records | Where-Object { $_.Url -notmatch '^https://' -or $_.RootHubUrl -notmatch '^https://' })
    if ($badUrl.Count -gt 0) { throw "$($badUrl.Count) record(s) have a Url or RootHubUrl that is not https (first: $($badUrl[0].Key)). Nothing was changed." }
    $tooLong = @($records | Where-Object { $_.Url.Length -gt 255 -or $_.Title.Length -gt 255 })
    if ($tooLong.Count -gt 0) { throw "$($tooLong.Count) record(s) have a Url or Title longer than 255 characters, which a SharePoint link column cannot hold (first: $($tooLong[0].Key)). Nothing was changed." }

    $byHub = [ordered]@{}
    foreach ($group in @($records | Group-Object -Property { ([string]$_.RootHubUrl).Trim().TrimEnd('/') } | Sort-Object -Property Name)) {
        $dupes = @($group.Group | Group-Object -Property Key | Where-Object Count -gt 1)
        if ($dupes.Count -gt 0) { throw "Root hub $($group.Name) has duplicate keys: $(($dupes | Select-Object -First 5 -ExpandProperty Name) -join ', '). Nothing was changed." }
        $byHub[$group.Name] = @($group.Group)
    }
    if ($HubUrl) {
        $wanted = @($HubUrl | ForEach-Object { ([string]$_).Trim().TrimEnd('/').ToLowerInvariant() })
        $unknown = @($wanted | Where-Object { $_ -notin @($byHub.Keys | ForEach-Object { $_.ToLowerInvariant() }) })
        if ($unknown.Count -gt 0) { throw "-HubUrl not in the records: $($unknown -join ', '). Nothing was changed." }
        foreach ($k in @($byHub.Keys)) { if ($k.ToLowerInvariant() -notin $wanted) { $byHub.Remove($k) } }
    }
    $hostUri = [System.Uri]($byHub.Keys | Select-Object -First 1)
    $sharePointHost = $hostUri.GetLeftPart([System.UriPartial]::Authority)
    $otherHost = @($byHub.Keys | Where-Object { ([System.Uri]$_).GetLeftPart([System.UriPartial]::Authority) -ne $sharePointHost })
    if ($otherHost.Count -gt 0) { throw "Root hubs on more than one host ($sharePointHost and $($otherHost[0])). Nothing was changed." }
    #endregion

    Write-Information -MessageData "=== New-PTCCSiteDirectory v$ScriptVersion ==="
    Write-Information -MessageData "Mode             : $(if ($WhatIfPreference) { 'WhatIf (dry run) -- nothing is created or changed' } else { 'LIVE -- creates or refreshes the site directory on each root hub' })"
    Write-Information -MessageData "PowerShell       : $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition))"
    Write-Information -MessageData "Windows account  : $env:USERDOMAIN\$env:USERNAME (any account is fine)"
    Write-Information -MessageData "Records          : $resolvedRecords ($($records.Count) rows)"
    Write-Information -MessageData "Root hubs        : $($byHub.Count)$(if ($HubUrl) { ' (limited by -HubUrl)' }) on $sharePointHost"
    Write-Information -MessageData "List / page      : '$ListTitle' at $ListUrl; SitePages/$PageName.aspx; view '$ViewTitle'"
    Write-Information -MessageData "Hub-bar link     : $(if ($NoNavigationLink) { 'not added (-NoNavigationLink)' } else { "'$NavigationTitle' (added once, never edited)" })"
    Write-Information -MessageData "Stale items      : $(if ($RemoveStale) { 'DELETED when created by this script' } else { 'reported only' })"
    Write-Information -MessageData "Ledger           : $ledgerPath"

    if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) { throw 'PnP.PowerShell is not installed for this account: Install-Module PnP.PowerShell -Scope CurrentUser' }
    Import-Module -Name PnP.PowerShell -ErrorAction Stop

    #region Sign-in (adapted from Set-PTCCHubNavigation.ps1 1.3.0)
    $script:Auth = $null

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
        return ([System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($payload)) | ConvertFrom-Json)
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

    function Connect-PTCCDeviceCode {
        [CmdletBinding()]
        [OutputType([string])]
        param(
            [Parameter(Mandatory)][string]$HostUrl,
            [Parameter(Mandatory)][string]$AppClientId,
            [Parameter(Mandatory)][string]$TenantId,
            [Parameter(Mandatory)][string]$ExpectedAccount,
            [switch]$NoBrowser
        )
        $scope = "$HostUrl/.default openid profile offline_access"
        $dcStatus = 0
        $dc = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/devicecode" `
            -Body @{ client_id = $AppClientId; scope = $scope } -ContentType 'application/x-www-form-urlencoded' `
            -SkipHttpErrorCheck -StatusCodeVariable dcStatus
        if ([int]$dcStatus -ne 200 -or -not $dc.PSObject.Properties['user_code']) {
            $err = if ($dc -and $dc.PSObject.Properties['error_description']) { $dc.error_description } else { "HTTP $dcStatus" }
            throw "Device code request failed: $err"
        }
        Write-Information -MessageData ''
        Write-Information -MessageData '=================================================================='
        Write-Information -MessageData "  CODE: $($dc.user_code)"
        Write-Information -MessageData "  Enter it at $($dc.verification_uri) and sign in as $ExpectedAccount"
        Write-Information -MessageData "  (code expires in $([int]($dc.expires_in / 60)) minutes)"
        Write-Information -MessageData '=================================================================='
        if (-not $NoBrowser) {
            try {
                Start-Process -FilePath 'msedge.exe' -ArgumentList '-inprivate', $dc.verification_uri -ErrorAction Stop -WhatIf:$false -Confirm:$false
                Write-Information -MessageData 'Opened an InPrivate Edge window for the code.'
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
        $claims = ConvertFrom-JwtPayload -Jwt $tokenResponse.id_token
        $signedIn = ''
        foreach ($claim in @('preferred_username', 'upn', 'email')) {
            $prop = $claims.PSObject.Properties[$claim]
            if ($prop -and $prop.Value) { $signedIn = [string]$prop.Value; break }
        }
        if ($signedIn -ine $ExpectedAccount) {
            throw "Signed in as '$signedIn', expected '$ExpectedAccount'. Nothing was changed. Rerun and sign in as $ExpectedAccount in the InPrivate window."
        }
        $script:Auth = @{
            ClientId     = $AppClientId
            TenantId     = $TenantId
            AccessToken  = [string]$tokenResponse.access_token
            RefreshToken = if ($tokenResponse.PSObject.Properties['refresh_token']) { [string]$tokenResponse.refresh_token } else { '' }
            ExpiresOn    = (Get-Date).AddSeconds([int]$tokenResponse.expires_in)
            Scope        = $scope
        }
        return $signedIn
    }

    function Get-PTCCSiteConnection {
        # Returns a PnP connection to the site, refreshing the token when within 5 minutes of expiry.
        [CmdletBinding()]
        param([Parameter(Mandatory)][string]$SiteUrl)
        if (($script:Auth.ExpiresOn - (Get-Date)).TotalMinutes -lt 5) {
            if (-not $script:Auth.RefreshToken) { throw 'The access token is about to expire and no refresh token was issued. Rerun; finished hubs find nothing left to do.' }
            $result = Invoke-TokenEndpoint -TenantId $script:Auth.TenantId -Body @{
                grant_type    = 'refresh_token'
                client_id     = $script:Auth.ClientId
                refresh_token = $script:Auth.RefreshToken
                scope         = $script:Auth.Scope
            }
            if ($result.StatusCode -ne 200) { throw "Token refresh failed (HTTP $($result.StatusCode)). Rerun; finished hubs find nothing left to do." }
            $script:Auth.AccessToken = [string]$result.Response.access_token
            if ($result.Response.PSObject.Properties['refresh_token']) { $script:Auth.RefreshToken = [string]$result.Response.refresh_token }
            $script:Auth.ExpiresOn = (Get-Date).AddSeconds([int]$result.Response.expires_in)
        }
        return (Connect-PnPOnline -Url $SiteUrl -AccessToken $script:Auth.AccessToken -ReturnConnection -ErrorAction Stop)
    }

    $who = Connect-PTCCDeviceCode -HostUrl $sharePointHost -AppClientId $ClientId -TenantId $Tenant -ExpectedAccount $ExpectedSignInAccount -NoBrowser:$NoAutoBrowser
    Write-Information -MessageData "Signed in as     : $who"
    #endregion

    #region Helpers
    function Get-PTCCItemValue {
        # Normalises a list item field value to a comparable string.
        [CmdletBinding()]
        [OutputType([string])]
        param([AllowNull()][object]$Item, [Parameter(Mandatory)][string]$Field)
        $value = $null
        try { $value = $Item[$Field] } catch { $value = $null }
        if ($null -eq $value) { return '' }
        if ($value -is [Microsoft.SharePoint.Client.FieldUrlValue]) { return "$($value.Url), $($value.Description)" }
        if ($value -is [double] -or $value -is [int]) { return ([string][int]$value) }
        return [string]$value
    }

    function Get-PTCCRecordValue {
        # Optional record columns: empty when the records file predates them.
        [CmdletBinding()]
        [OutputType([string])]
        param([Parameter(Mandatory)][object]$Record, [Parameter(Mandatory)][string]$Name)
        $prop = $Record.PSObject.Properties[$Name]
        if ($null -eq $prop -or $null -eq $prop.Value) { return '' }
        return [string]$prop.Value
    }

    function Get-PTCCDesiredValue {
        [CmdletBinding()]
        [OutputType([System.Collections.Specialized.OrderedDictionary])]
        param([Parameter(Mandatory)][object]$Record)
        $level = 0
        [void][int]::TryParse([string]$Record.Level, [ref]$level)
        return ConvertTo-PTCCFieldPrefix -Table ([ordered]@{
            Title            = [string]$Record.Title
            __FP__Key           = [string]$Record.Key
            __FP__SiteLink      = "$([string]$Record.Url), $([string]$Record.Title)"
            __FP__SiteType      = [string]$Record.SiteType
            __FP__Level         = [string]$level
            __FP__SiteGroup     = [string]$Record.SiteGroup
            __FP__ParentSite    = [string]$Record.ParentSite
            __FP__OnPremAddress = [string]$Record.OnPremUrl
            __FP__BusinessUnit  = [string]$Record.BusinessUnit
            __FP__Status        = [string]$Record.Status
            __FP__Source        = $SourceTag
            __FP__PromotedFrom    = [string](Get-PTCCRecordValue -Record $Record -Name 'PromotedFrom')
            __FP__PromotedFromUrl = [string](Get-PTCCRecordValue -Record $Record -Name 'PromotedFromUrl')
        })
    }

    $fieldXml = ConvertTo-PTCCFieldPrefix -Table ([ordered]@{
        __FP__Key           = '<Field Type="Text" Name="__FP__Key" StaticName="__FP__Key" DisplayName="Key" Indexed="TRUE" MaxLength="64" />'
        __FP__SiteLink      = '<Field Type="URL" Name="__FP__SiteLink" StaticName="__FP__SiteLink" DisplayName="Link" Format="Hyperlink" />'
        __FP__SiteType      = '<Field Type="Choice" Name="__FP__SiteType" StaticName="__FP__SiteType" DisplayName="Type" Format="Dropdown"><CHOICES><CHOICE>Intranet hub</CHOICE><CHOICE>Site collection</CHOICE><CHOICE>Promoted site</CHOICE><CHOICE>Subsite</CHOICE></CHOICES></Field>'
        __FP__Level         = '<Field Type="Number" Name="__FP__Level" StaticName="__FP__Level" DisplayName="Level" Decimals="0" Min="0" />'
        __FP__SiteGroup     = '<Field Type="Text" Name="__FP__SiteGroup" StaticName="__FP__SiteGroup" DisplayName="Site collection" MaxLength="255" />'
        __FP__ParentSite    = '<Field Type="Text" Name="__FP__ParentSite" StaticName="__FP__ParentSite" DisplayName="Parent site" MaxLength="255" />'
        __FP__OnPremAddress = '<Field Type="Note" Name="__FP__OnPremAddress" StaticName="__FP__OnPremAddress" DisplayName="Old on-prem address" RichText="FALSE" NumLines="2" />'
        __FP__BusinessUnit  = '<Field Type="Text" Name="__FP__BusinessUnit" StaticName="__FP__BusinessUnit" DisplayName="Business unit" MaxLength="255" />'
        __FP__Status        = '<Field Type="Text" Name="__FP__Status" StaticName="__FP__Status" DisplayName="Migration status" MaxLength="255" />'
        __FP__Source        = '<Field Type="Text" Name="__FP__Source" StaticName="__FP__Source" DisplayName="Source" MaxLength="64" />'
        __FP__PromotedFrom    = '<Field Type="Text" Name="__FP__PromotedFrom" StaticName="__FP__PromotedFrom" DisplayName="Promoted from" MaxLength="255" />'
        __FP__PromotedFromUrl = '<Field Type="Note" Name="__FP__PromotedFromUrl" StaticName="__FP__PromotedFromUrl" DisplayName="Original copy (SharePoint Online)" RichText="FALSE" NumLines="2" />'
    })
    $viewFields = @(@('__FP__SiteLink', '__FP__SiteType', '__FP__Level', '__FP__ParentSite', '__FP__PromotedFrom', '__FP__PromotedFromUrl', '__FP__OnPremAddress') | ForEach-Object -Process { $_.Replace('__FP__', $script:FieldPrefix) })
    $viewQuery = '<GroupBy Collapse="TRUE" GroupLimit="100"><FieldRef Name="__FP__SiteGroup" /></GroupBy><OrderBy><FieldRef Name="__FP__Level" /><FieldRef Name="Title" /></OrderBy>'.Replace('__FP__', $script:FieldPrefix)
    #endregion

    $ledgerRows = [System.Collections.Generic.List[object]]::new()
    $hubIndex = 0

    foreach ($hub in @($byHub.Keys)) {
        $hubIndex++
        $hubRecords = @($byHub[$hub])
        $bu = [string]$hubRecords[0].BusinessUnit
        $row = [ordered]@{
            RootHubUrl = $hub; BusinessUnit = $bu; Records = $hubRecords.Count; List = ''; FieldsAdded = 0
            ItemsAdded = 0; ItemsUpdated = 0; ItemsUnchanged = 0; Stale = 0; StaleRemoved = 0
            View = ''; Page = ''; NavigationLink = ''; Outcome = ''; Message = ''
        }
        Write-Progress -Activity 'Site directory' -Status "$hubIndex/$($byHub.Count) $hub" -PercentComplete (($hubIndex / [Math]::Max(1, $byHub.Count)) * 100)
        try {
            $conn = Get-PTCCSiteConnection -SiteUrl $hub
            $web = Get-PnPWeb -Connection $conn -Includes ServerRelativeUrl -ErrorAction Stop
            $pageUrl = "$hub/SitePages/$PageName.aspx"

            # 1. List and columns
            $list = Get-PnPList -Identity $ListUrl -Connection $conn -ErrorAction SilentlyContinue
            if ($null -eq $list) {
                if ($PSCmdlet.ShouldProcess($hub, "Create list '$ListTitle' at $ListUrl")) {
                    $list = New-PnPList -Title $ListTitle -Url $ListUrl -Template GenericList -Connection $conn -ErrorAction Stop
                    $row.List = 'Created'
                    $ledgerRows.Add([pscustomobject]@{ RootHubUrl = $hub; Object = 'List'; Identity = [string]$list.Id; Url = "$hub/$ListUrl"; CreatedOn = (Get-Date).ToString('o'); ScriptVersion = $ScriptVersion })
                }
                else { $row.List = 'WouldCreate' }
            }
            else { $row.List = 'Exists' }

            $existingFields = @()
            if ($null -ne $list) { $existingFields = @(Get-PnPField -List $list -Connection $conn -ErrorAction Stop | ForEach-Object { $_.InternalName }) }
            foreach ($name in $fieldXml.Keys) {
                if ($name -in $existingFields) { continue }
                if ($null -ne $list -and $PSCmdlet.ShouldProcess("$hub/$ListUrl", "Add column $name")) {
                    Add-PnPFieldFromXml -List $list -FieldXml $fieldXml[$name] -Connection $conn -ErrorAction Stop | Out-Null
                }
                $row.FieldsAdded++
            }
            if ($null -ne $list -and $row.List -eq 'Created' -and -not $WhatIfPreference) {
                Set-PnPField -List $list -Identity 'Title' -Values @{ Title = 'Site' } -Connection $conn -ErrorAction Stop | Out-Null
            }

            # 2. Items
            $existing = @{}
            if ($null -ne $list -and ($row.List -ne 'Created')) {
                foreach ($item in @(Get-PnPListItem -List $list -PageSize 1000 -Fields (@('Title') + @($fieldXml.Keys)) -Connection $conn -ErrorAction Stop)) {
                    $key = Get-PTCCItemValue -Item $item -Field "$($script:FieldPrefix)Key"
                    if ($key) { $existing[$key] = $item }
                }
            }
            $toAdd = [System.Collections.Generic.List[object]]::new()
            $toUpdate = [System.Collections.Generic.List[object]]::new()
            foreach ($rec in $hubRecords) {
                $desired = Get-PTCCDesiredValue -Record $rec
                if (-not $existing.ContainsKey([string]$rec.Key)) { $toAdd.Add($desired); continue }
                $item = $existing[[string]$rec.Key]
                $changed = @($desired.Keys | Where-Object { (Get-PTCCItemValue -Item $item -Field $_) -cne [string]$desired[$_] })
                if ($changed.Count -gt 0) { $toUpdate.Add([pscustomobject]@{ Id = $item.Id; Values = $desired }) }
                else { $row.ItemsUnchanged++ }
            }
            $recordKeys = @($hubRecords | ForEach-Object { [string]$_.Key })
            $stale = @($existing.Keys | Where-Object { $_ -notin $recordKeys } | Where-Object { (Get-PTCCItemValue -Item $existing[$_] -Field "$($script:FieldPrefix)Source") -eq $SourceTag })
            $row.Stale = $stale.Count

            if ($toAdd.Count + $toUpdate.Count -gt 0) {
                if ($null -ne $list -and $PSCmdlet.ShouldProcess("$hub/$ListUrl", "Add $($toAdd.Count) and update $($toUpdate.Count) directory item(s)")) {
                    for ($start = 0; $start -lt $toAdd.Count; $start += $BatchSize) {
                        $batch = New-PnPBatch -Connection $conn
                        foreach ($v in @($toAdd | Select-Object -Skip $start -First $BatchSize)) {
                            Add-PnPListItem -List $list -Values ([hashtable]$v) -Batch $batch -Connection $conn | Out-Null
                        }
                        Invoke-PnPBatch -Batch $batch -Connection $conn -ErrorAction Stop | Out-Null
                    }
                    for ($start = 0; $start -lt $toUpdate.Count; $start += $BatchSize) {
                        $batch = New-PnPBatch -Connection $conn
                        foreach ($u in @($toUpdate | Select-Object -Skip $start -First $BatchSize)) {
                            Set-PnPListItem -List $list -Identity $u.Id -Values ([hashtable]$u.Values) -Batch $batch -Connection $conn | Out-Null
                        }
                        Invoke-PnPBatch -Batch $batch -Connection $conn -ErrorAction Stop | Out-Null
                    }
                }
                $row.ItemsAdded = $toAdd.Count
                $row.ItemsUpdated = $toUpdate.Count
            }
            if ($RemoveStale -and $stale.Count -gt 0 -and $null -ne $list) {
                if ($PSCmdlet.ShouldProcess("$hub/$ListUrl", "Delete $($stale.Count) stale item(s) created by this script")) {
                    $batch = New-PnPBatch -Connection $conn
                    foreach ($key in $stale) { Remove-PnPListItem -List $list -Identity $existing[$key].Id -Batch $batch -Connection $conn | Out-Null }
                    Invoke-PnPBatch -Batch $batch -Connection $conn -ErrorAction Stop | Out-Null
                }
                $row.StaleRemoved = $stale.Count
            }

            # 3. View
            $view = $null
            if ($null -ne $list) { $view = Get-PnPView -List $list -Identity $ViewTitle -Includes 'ViewFields' -Connection $conn -ErrorAction SilentlyContinue }
            if ($null -eq $view) {
                if ($null -ne $list -and $PSCmdlet.ShouldProcess("$hub/$ListUrl", "Create default view '$ViewTitle' grouped by site collection")) {
                    $view = Add-PnPView -List $list -Title $ViewTitle -Fields $viewFields -Query $viewQuery -RowLimit 500 -Paged -SetAsDefault -Connection $conn -ErrorAction Stop
                    $row.View = 'Created'
                    $ledgerRows.Add([pscustomobject]@{ RootHubUrl = $hub; Object = 'View'; Identity = [string]$view.Id; Url = "$hub/$ListUrl"; CreatedOn = (Get-Date).ToString('o'); ScriptVersion = $ScriptVersion })
                }
                else { $row.View = 'WouldCreate' }
            }
            else {
                $row.View = 'Exists'
                $current = @($view.ViewFields)
                $missingInView = @($viewFields | Where-Object { $_ -notin $current })
                if ($missingInView.Count -gt 0) {
                    if ($PSCmdlet.ShouldProcess("$hub/$ListUrl", "Add column(s) $($missingInView -join ', ') to view '$ViewTitle'")) {
                        Set-PnPView -List $list -Identity $view.Id -Fields (@($current) + @($missingInView)) -Connection $conn -ErrorAction Stop | Out-Null
                        $row.View = "Exists (added $($missingInView.Count) column(s))"
                    }
                    else { $row.View = "Exists (would add $($missingInView.Count) column(s))" }
                }
            }

            # 4. Page
            $page = $null
            try { $page = Get-PnPPage -Identity $PageName -Connection $conn -ErrorAction Stop } catch { $page = $null }
            if ($null -eq $page) {
                if ($null -ne $list -and $null -ne $view -and $PSCmdlet.ShouldProcess($pageUrl, 'Create and publish the site directory page')) {
                    $intro = "<p>Every SharePoint site of $([System.Net.WebUtility]::HtmlEncode($bu)), grouped by site collection. Open a group to see its sites, select a link to open the site, or use the list's search and filters. The old on-prem address is shown for each site, so you can find a site you knew by its old link.</p><p>You need access to a site to open it. This directory is generated from the migration records.</p>"
                    Add-PnPPage -Name $PageName -Title "$bu site directory" -LayoutType Article -Connection $conn -ErrorAction Stop | Out-Null
                    Add-PnPPageTextPart -Page $PageName -Text $intro -Connection $conn -ErrorAction Stop | Out-Null
                    $wpProps = @{
                        isDocumentLibrary  = $false
                        selectedListId     = [string]$list.Id
                        selectedListUrl    = "$($web.ServerRelativeUrl.TrimEnd('/'))/$ListUrl"
                        webRelativeListUrl = "/$ListUrl"
                        listTitle          = $ListTitle
                        selectedViewId     = [string]$view.Id
                        hideCommandBar     = $false
                        webpartHeightKey   = 4
                    }
                    Add-PnPPageWebPart -Page $PageName -DefaultWebPartType List -WebPartProperties $wpProps -Connection $conn -ErrorAction Stop | Out-Null
                    Set-PnPPage -Identity $PageName -CommentsEnabled:$false -Publish -Connection $conn -ErrorAction Stop | Out-Null
                    $row.Page = 'Created'
                    $ledgerRows.Add([pscustomobject]@{ RootHubUrl = $hub; Object = 'Page'; Identity = $PageName; Url = $pageUrl; CreatedOn = (Get-Date).ToString('o'); ScriptVersion = $ScriptVersion })
                }
                else { $row.Page = 'WouldCreate' }
            }
            else { $row.Page = 'Exists (not edited)' }

            # 5. Hub-bar link
            if ($NoNavigationLink) { $row.NavigationLink = 'Skipped (-NoNavigationLink)' }
            else {
                $pageKey = $pageUrl.ToLowerInvariant()
                $pageRel = ("$($web.ServerRelativeUrl.TrimEnd('/'))/SitePages/$PageName.aspx").ToLowerInvariant()
                $nodes = @(Get-PnPNavigationNode -Location TopNavigationBar -Connection $conn -ErrorAction Stop)
                $hasLink = @($nodes | Where-Object { ([string]$_.Url).ToLowerInvariant() -in @($pageKey, $pageRel) }).Count -gt 0
                if ($hasLink) { $row.NavigationLink = 'Exists' }
                elseif ($PSCmdlet.ShouldProcess($hub, "Add hub-bar link '$NavigationTitle' -> $pageUrl")) {
                    $node = Add-PnPNavigationNode -Location TopNavigationBar -Title $NavigationTitle -Url $pageUrl -Connection $conn -ErrorAction Stop
                    $row.NavigationLink = 'Added'
                    $ledgerRows.Add([pscustomobject]@{ RootHubUrl = $hub; Object = 'NavigationNode'; Identity = [string]$node.Id; Url = $pageUrl; CreatedOn = (Get-Date).ToString('o'); ScriptVersion = $ScriptVersion })
                }
                else { $row.NavigationLink = 'WouldAdd' }
            }
            $row.Outcome = if ($WhatIfPreference) { 'WhatIf' } else { 'Done' }
        }
        catch {
            $row.Outcome = 'Failed'
            $row.Message = $_.Exception.Message
            Write-Warning "$hub FAILED: $($_.Exception.Message)"
        }
        $prefix = if ($WhatIfPreference) { 'would add' } else { 'added' }
        Write-Information -MessageData ("[{0}/{1}] {2,-8} {3}  list {4}; {5} {6}, updated {7}, unchanged {8}, stale {9}; view {10}; page {11}; link {12}" -f $hubIndex, $byHub.Count, $row.Outcome, $hub, $row.List, $prefix, $row.ItemsAdded, $row.ItemsUpdated, $row.ItemsUnchanged, $row.Stale, $row.View, $row.Page, $row.NavigationLink)
        $results.Add([pscustomobject]$row)
    }
    Write-Progress -Activity 'Site directory' -Completed

    #region Outputs
    $results | Export-Csv -LiteralPath $resultsCsvPath -NoTypeInformation -Encoding utf8 -WhatIf:$false -Confirm:$false
    if ($ledgerRows.Count -gt 0) {
        $ledgerRows | Export-Csv -LiteralPath $ledgerPath -NoTypeInformation -Encoding utf8 -Append -WhatIf:$false -Confirm:$false
    }
    Write-Information -MessageData ''
    Write-Information -MessageData '=== Run summary ==='
    foreach ($g in @($results | Group-Object -Property Outcome | Sort-Object -Property Name)) {
        Write-Information -MessageData ("  {0,-10} {1}" -f $g.Name, $g.Count)
    }
    Write-Information -MessageData ("  Items {0} {1}, updated {2}, unchanged {3}, stale {4}" -f $(if ($WhatIfPreference) { 'would add' } else { 'added' }), (($results | Measure-Object -Property ItemsAdded -Sum).Sum), (($results | Measure-Object -Property ItemsUpdated -Sum).Sum), (($results | Measure-Object -Property ItemsUnchanged -Sum).Sum), (($results | Measure-Object -Property Stale -Sum).Sum))
    Write-Information -MessageData "Results CSV      : $resultsCsvPath"
    if ($ledgerRows.Count -gt 0) { Write-Information -MessageData "Ledger           : $ledgerPath ($($ledgerRows.Count) object(s) created this run)" }
    if (-not $WhatIfPreference) { Write-Information -MessageData 'Hub navigation is cached: the new link can take a while to show on every associated site.' }
    $failed = @($results | Where-Object Outcome -eq 'Failed')
    if ($failed.Count -gt 0) { Write-Warning "$($failed.Count) hub(s) failed; see the Message column in $resultsCsvPath. A rerun repeats only what is missing." }
    #endregion
}
finally {
    if ($transcriptOn) { Stop-Transcript -WhatIf:$false -Confirm:$false | Out-Null }
}
if (@($results | Where-Object Outcome -eq 'Failed').Count -gt 0) { exit 1 }
exit 0
# End of Script
