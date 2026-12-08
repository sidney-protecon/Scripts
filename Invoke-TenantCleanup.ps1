#Requires -Modules Microsoft.Graph.Authentication, Microsoft.Graph.Users, Microsoft.Graph.Groups, Microsoft.Graph.Applications

<#
.SYNOPSIS
    Removes all Azure AD / M365 identities not present in an exclusion list.

.DESCRIPTION
    Connects to Microsoft Graph and removes:
      - Users
      - Groups
      - Service Principals / App Registrations
    Any identity whose ObjectId or UPN/DisplayName appears in the exclusion file is skipped.

.PARAMETER ExclusionFile
    Path to a JSON or CSV file containing identities to preserve.
    See exclusions.sample.json / exclusions.sample.csv for the expected format.

.PARAMETER IdentityTypes
    Which identity types to process. Accepts one or more of: Users, Groups, ServicePrincipals.
    Defaults to all three.

.PARAMETER WhatIf
    Runs the script in dry-run mode — logs what WOULD be deleted without making any changes.

.PARAMETER LogPath
    Path for the output log file. Defaults to .\TenantCleanup_<timestamp>.log

.EXAMPLE
    # Dry run against all identity types
    .\Invoke-TenantCleanup.ps1 -ExclusionFile .\exclusions.json -WhatIf

.EXAMPLE
    # Live run — Users and Groups only
    .\Invoke-TenantCleanup.ps1 -ExclusionFile .\exclusions.json -IdentityTypes Users, Groups

.EXAMPLE
    # Full cleanup with a CSV exclusion file
    .\Invoke-TenantCleanup.ps1 -ExclusionFile .\exclusions.csv
#>

[CmdletBinding(SupportsShouldProcess)]
param (
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path $_ })]
    [string]$ExclusionFile,

    [ValidateSet('Users', 'Groups', 'ServicePrincipals')]
    [string[]]$IdentityTypes = @('Users', 'Groups', 'ServicePrincipals'),

    [string]$LogPath = ".\TenantCleanup_$(Get-Date -Format 'yyyyMMdd_HHmmss').log"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# ─────────────────────────────────────────────────────────────
# REGION: Logging
# ─────────────────────────────────────────────────────────────
function Write-Log {
    param(
        [string]$Message,
        [ValidateSet('INFO','WARN','ERROR','ACTION','SKIP','DRY')]
        [string]$Level = 'INFO'
    )
    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $line = "[$timestamp] [$Level] $Message"
    $line | Tee-Object -FilePath $LogPath -Append | Out-Null

    $color = switch ($Level) {
        'INFO'   { 'Cyan' }
        'WARN'   { 'Yellow' }
        'ERROR'  { 'Red' }
        'ACTION' { 'Green' }
        'SKIP'   { 'Gray' }
        'DRY'    { 'Magenta' }
    }
    Write-Host $line -ForegroundColor $color
}

# ─────────────────────────────────────────────────────────────
# REGION: Load Exclusion File
# ─────────────────────────────────────────────────────────────
function Import-ExclusionList {
    param([string]$Path)

    $ext = [System.IO.Path]::GetExtension($Path).ToLower()
    $entries = @()

    switch ($ext) {
        '.json' {
            $raw = Get-Content $Path -Raw | ConvertFrom-Json
            # Support both a flat array and a { exclusions: [] } wrapper
            $entries = if ($raw.PSObject.Properties.Name -contains 'exclusions') {
                $raw.exclusions
            } else {
                $raw
            }
        }
        '.csv' {
            $entries = Import-Csv -Path $Path
        }
        default {
            throw "Unsupported exclusion file format '$ext'. Use .json or .csv."
        }
    }

    # Normalise: collect objectId, upn, and displayName into lookup sets
    $ids          = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $upns         = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $displayNames = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)

    foreach ($e in $entries) {
        if ($e.objectId)     { [void]$ids.Add($e.objectId.Trim()) }
        if ($e.upn)          { [void]$upns.Add($e.upn.Trim()) }
        if ($e.displayName)  { [void]$displayNames.Add($e.displayName.Trim()) }
    }

    Write-Log "Exclusion list loaded — ObjectIds: $($ids.Count) | UPNs: $($upns.Count) | DisplayNames: $($displayNames.Count)"
    return @{ Ids = $ids; Upns = $upns; DisplayNames = $displayNames }
}

# ─────────────────────────────────────────────────────────────
# REGION: Exclusion Check
# ─────────────────────────────────────────────────────────────
function Test-IsExcluded {
    param(
        [hashtable]$Exclusions,
        [string]$ObjectId,
        [string]$Upn,
        [string]$DisplayName
    )
    return (
        $Exclusions.Ids.Contains($ObjectId) -or
        ($Upn          -and $Exclusions.Upns.Contains($Upn)) -or
        ($DisplayName  -and $Exclusions.DisplayNames.Contains($DisplayName))
    )
}

# ─────────────────────────────────────────────────────────────
# REGION: Connect to Graph
# ─────────────────────────────────────────────────────────────
function Connect-ToGraph {
    Write-Log "Connecting to Microsoft Graph..."

    $requiredScopes = @(
        'User.ReadWrite.All',
        'Group.ReadWrite.All',
        'Application.ReadWrite.All',
        'Directory.ReadWrite.All'
    )

    Connect-MgGraph -Scopes $requiredScopes -NoWelcome
    $ctx = Get-MgContext
    Write-Log "Connected as: $($ctx.Account) | TenantId: $($ctx.TenantId)"
}

# ─────────────────────────────────────────────────────────────
# REGION: Process Users
# ─────────────────────────────────────────────────────────────
function Remove-TenantUsers {
    param([hashtable]$Exclusions, [bool]$DryRun)

    Write-Log "─── Processing USERS ───"
    $stats = @{ Total = 0; Skipped = 0; Deleted = 0; Failed = 0 }

    $users = Get-MgUser -All -Property Id, UserPrincipalName, DisplayName, AccountEnabled |
             Select-Object Id, UserPrincipalName, DisplayName, AccountEnabled

    $stats.Total = $users.Count
    Write-Log "Found $($stats.Total) users in tenant."

    foreach ($user in $users) {
        if (Test-IsExcluded -Exclusions $Exclusions `
                             -ObjectId $user.Id `
                             -Upn $user.UserPrincipalName `
                             -DisplayName $user.DisplayName) {
            Write-Log "SKIP  User: $($user.UserPrincipalName) [$($user.Id)]" -Level SKIP
            $stats.Skipped++
            continue
        }

        if ($DryRun) {
            Write-Log "DRY   Would delete User: $($user.UserPrincipalName) [$($user.Id)]" -Level DRY
            $stats.Deleted++
        } else {
            try {
                Remove-MgUser -UserId $user.Id -Confirm:$false
                Write-Log "DELETED User: $($user.UserPrincipalName) [$($user.Id)]" -Level ACTION
                $stats.Deleted++
            } catch {
                Write-Log "FAILED to delete User $($user.UserPrincipalName): $_" -Level ERROR
                $stats.Failed++
            }
        }
    }

    Write-Log "Users — Total: $($stats.Total) | Skipped: $($stats.Skipped) | Deleted: $($stats.Deleted) | Failed: $($stats.Failed)"
    return $stats
}

# ─────────────────────────────────────────────────────────────
# REGION: Process Groups
# ─────────────────────────────────────────────────────────────
function Remove-TenantGroups {
    param([hashtable]$Exclusions, [bool]$DryRun)

    Write-Log "─── Processing GROUPS ───"
    $stats = @{ Total = 0; Skipped = 0; Deleted = 0; Failed = 0 }

    $groups = Get-MgGroup -All -Property Id, DisplayName, GroupTypes, Mail |
              Select-Object Id, DisplayName, GroupTypes, Mail

    $stats.Total = $groups.Count
    Write-Log "Found $($stats.Total) groups in tenant."

    foreach ($group in $groups) {
        if (Test-IsExcluded -Exclusions $Exclusions `
                             -ObjectId $group.Id `
                             -Upn $group.Mail `
                             -DisplayName $group.DisplayName) {
            Write-Log "SKIP  Group: $($group.DisplayName) [$($group.Id)]" -Level SKIP
            $stats.Skipped++
            continue
        }

        if ($DryRun) {
            Write-Log "DRY   Would delete Group: $($group.DisplayName) [$($group.Id)]" -Level DRY
            $stats.Deleted++
        } else {
            try {
                Remove-MgGroup -GroupId $group.Id -Confirm:$false
                Write-Log "DELETED Group: $($group.DisplayName) [$($group.Id)]" -Level ACTION
                $stats.Deleted++
            } catch {
                Write-Log "FAILED to delete Group $($group.DisplayName): $_" -Level ERROR
                $stats.Failed++
            }
        }
    }

    Write-Log "Groups — Total: $($stats.Total) | Skipped: $($stats.Skipped) | Deleted: $($stats.Deleted) | Failed: $($stats.Failed)"
    return $stats
}

# ─────────────────────────────────────────────────────────────
# REGION: Process Service Principals / App Registrations
# ─────────────────────────────────────────────────────────────
function Remove-TenantServicePrincipals {
    param([hashtable]$Exclusions, [bool]$DryRun)

    Write-Log "─── Processing SERVICE PRINCIPALS / APP REGISTRATIONS ───"
    $stats = @{ Total = 0; Skipped = 0; Deleted = 0; Failed = 0 }

    # Retrieve both SPs and their linked App Registrations
    $sps = Get-MgServicePrincipal -All -Property Id, DisplayName, AppId, ServicePrincipalType |
           Select-Object Id, DisplayName, AppId, ServicePrincipalType

    $stats.Total = $sps.Count
    Write-Log "Found $($stats.Total) service principals in tenant."

    # Build a map of AppId -> Application ObjectId for cleanup
    $appMap = @{}
    Get-MgApplication -All -Property Id, AppId | ForEach-Object { $appMap[$_.AppId] = $_.Id }

    foreach ($sp in $sps) {
        # Skip Microsoft-owned first-party service principals
        if ($sp.ServicePrincipalType -eq 'MicrosoftApplication') {
            Write-Log "SKIP  First-party SP: $($sp.DisplayName) [$($sp.Id)]" -Level SKIP
            $stats.Skipped++
            continue
        }

        if (Test-IsExcluded -Exclusions $Exclusions `
                             -ObjectId $sp.Id `
                             -Upn $sp.AppId `
                             -DisplayName $sp.DisplayName) {
            Write-Log "SKIP  SP: $($sp.DisplayName) [$($sp.Id)]" -Level SKIP
            $stats.Skipped++
            continue
        }

        if ($DryRun) {
            Write-Log "DRY   Would delete SP: $($sp.DisplayName) [$($sp.Id)] (AppId: $($sp.AppId))" -Level DRY
            $stats.Deleted++
        } else {
            try {
                # Delete the Service Principal
                Remove-MgServicePrincipal -ServicePrincipalId $sp.Id -Confirm:$false
                Write-Log "DELETED SP: $($sp.DisplayName) [$($sp.Id)]" -Level ACTION

                # Also remove the App Registration if one exists
                if ($appMap.ContainsKey($sp.AppId)) {
                    $appObjId = $appMap[$sp.AppId]
                    Remove-MgApplication -ApplicationId $appObjId -Confirm:$false
                    Write-Log "DELETED App Registration linked to SP: $($sp.DisplayName) [AppObjId: $appObjId]" -Level ACTION
                }

                $stats.Deleted++
            } catch {
                Write-Log "FAILED to delete SP $($sp.DisplayName): $_" -Level ERROR
                $stats.Failed++
            }
        }
    }

    Write-Log "ServicePrincipals — Total: $($stats.Total) | Skipped: $($stats.Skipped) | Deleted: $($stats.Deleted) | Failed: $($stats.Failed)"
    return $stats
}

# ─────────────────────────────────────────────────────────────
# REGION: MAIN
# ─────────────────────────────────────────────────────────────

$dryRun = $WhatIfPreference.IsPresent

Write-Log "═══════════════════════════════════════════════════"
Write-Log " Invoke-TenantCleanup  |  $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
Write-Log " Mode     : $(if ($dryRun) { 'DRY RUN (no changes will be made)' } else { 'LIVE — changes WILL be applied' })"
Write-Log " Scope    : $($IdentityTypes -join ', ')"
Write-Log " Exclusions: $ExclusionFile"
Write-Log " Log      : $LogPath"
Write-Log "═══════════════════════════════════════════════════"

if (-not $dryRun) {
    $confirm = Read-Host "`n⚠️  LIVE MODE — identities WILL be permanently deleted. Type 'YES' to continue"
    if ($confirm -ne 'YES') {
        Write-Log "Aborted by user." -Level WARN
        exit 0
    }
}

$exclusions = Import-ExclusionList -Path $ExclusionFile
Connect-ToGraph

$summary = @{}

if ($IdentityTypes -contains 'Users') {
    $summary['Users'] = Remove-TenantUsers -Exclusions $exclusions -DryRun $dryRun
}
if ($IdentityTypes -contains 'Groups') {
    $summary['Groups'] = Remove-TenantGroups -Exclusions $exclusions -DryRun $dryRun
}
if ($IdentityTypes -contains 'ServicePrincipals') {
    $summary['ServicePrincipals'] = Remove-TenantServicePrincipals -Exclusions $exclusions -DryRun $dryRun
}

Write-Log "═══════════════════════════════════════════════════"
Write-Log " SUMMARY"
foreach ($type in $summary.Keys) {
    $s = $summary[$type]
    Write-Log " $type — Total: $($s.Total) | Skipped: $($s.Skipped) | Deleted: $($s.Deleted) | Failed: $($s.Failed)"
}
Write-Log " Log saved to: $LogPath"
Write-Log "═══════════════════════════════════════════════════"

Disconnect-MgGraph | Out-Null
Write-Log "Disconnected from Microsoft Graph. Done."
################################################### End of script ############################################################