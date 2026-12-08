# PTCC.ClientProfile.ps1 -- shared client profile block, version 1.0.0
# Author : Sidney Robin, ProteconCorp, LLC; assisted by ProteconCorp, LLC's commercially containerized AI
# Contact: sidney.robin@protecontech.com
# (c) 2026 ProteconCorp, LLC. Proprietary to ProteconCorp, LLC. Not for distribution without written authorization.
# Every PTCC script carries an identical copy of the region below, so scripts stay self-contained.
# Change it here first, bump its version, then update the copies.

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

# End of Script
