#Requires -Version 5.1

<#
.SYNOPSIS
    Checks whether specific SharePoint Online sites are Teams private or shared channel sites.

.DESCRIPTION
    Read-only. Connects to the SharePoint Online admin center and, for each site URL, reads the
    Teams channel properties (IsTeamsConnected, IsTeamsChannelConnected, TeamsChannelType,
    Template, RelatedGroupId) from Get-SPOSite -Detailed. With -ResolveTeamName, the owning
    Team (Microsoft 365 group) display name is looked up with Get-UnifiedGroup, which needs an
    existing Exchange Online session. Writes a timestamped CSV report, a log and a transcript,
    and prints a summary.

.PARAMETER AdminUrl
    SharePoint Online admin center URL, for example https://contoso-admin.sharepoint.com. Default:
    Tenant.AdminUrl from -ProfilePath.

.PARAMETER SiteUrl
    One or more site URLs to check. Use this or -InputCsv, not both.

.PARAMETER InputCsv
    CSV file with a "Url" column listing the site URLs to check.

.PARAMETER ResolveTeamName
    Also resolves the owning Team display name with Get-UnifiedGroup (connect to Exchange Online
    first with Connect-ExchangeOnline). Without a session the run continues without names.

.PARAMETER OutputPath
    Folder for the CSV report, log and transcript. Default: Paths.LocalOutputRoot from
    -ProfilePath, otherwise the current folder. Created if missing.

.PARAMETER ProfilePath
    Optional client profile (.psd1, profile format 1) that supplies Tenant.AdminUrl and
    Paths.LocalOutputRoot. A parameter on the command line wins over the profile.

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    .\Test-PTCCTeamsChannelSites.ps1 -AdminUrl 'https://contoso-admin.sharepoint.com' -SiteUrl 'https://contoso.sharepoint.com/sites/Finance-Budget'

.EXAMPLE
    .\Test-PTCCTeamsChannelSites.ps1 -ProfilePath 'C:\Data\Contoso\ClientProfile.psd1' -InputCsv '.\CandidateSites.csv' -ResolveTeamName

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 (Microsoft.Online.SharePoint.PowerShell); Exchange
                  Online session only for -ResolveTeamName

    Read-only against SharePoint Online and Exchange Online. Writes only the report, log and
    transcript under -OutputPath.

    Changelog
    2.0.0 (2026-12-09) Renamed from Test-TeamsChannelSites.ps1 (ProteconCorp, LLC naming) and made
                       client-neutral: no client admin URL or folder in help or defaults; -AdminUrl
                       and the output folder can come from a client profile (-ProfilePath); output
                       defaults to the current folder (created if missing) instead of a fixed client
                       server path. Bug fix: the input CSV 'Url' column check never fired (operator
                       precedence on -not ... -contains), so a CSV without the column ran with no
                       sites; empty URLs are skipped. Exit code 1 when any site could not be read.
                       Site properties read safely under strict mode (older module versions lack the
                       channel properties), transcript always stopped, Write-Information instead of
                       Write-Host, -Version/-v, labelled attribution block.
    1.0.0              Initial version.
#>

[CmdletBinding(DefaultParameterSetName = 'DirectList')]
param(
    [Parameter(ParameterSetName = 'DirectList')]
    [Parameter(ParameterSetName = 'FromCsv')]
    [string]$AdminUrl,

    [Parameter(Mandatory, ParameterSetName = 'DirectList')]
    [string[]]$SiteUrl,

    [Parameter(Mandatory, ParameterSetName = 'FromCsv')]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$InputCsv,

    [Parameter(ParameterSetName = 'DirectList')]
    [Parameter(ParameterSetName = 'FromCsv')]
    [switch]$ResolveTeamName,

    [Parameter(ParameterSetName = 'DirectList')]
    [Parameter(ParameterSetName = 'FromCsv')]
    [string]$OutputPath,

    [Parameter(ParameterSetName = 'DirectList')]
    [Parameter(ParameterSetName = 'FromCsv')]
    [string]$ProfilePath,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (-not $PSBoundParameters.ContainsKey('InformationAction')) { $InformationPreference = 'Continue' }

$ScriptName = 'Test-PTCCTeamsChannelSites'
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

function Get-PTCCRowValue {
    param([AllowNull()][object]$Row, [Parameter(Mandatory)][string]$Column)
    if ($null -eq $Row) { return $null }
    if ($Row.PSObject.Properties.Name -contains $Column) { return $Row.$Column }
    return $null
}

# --- Settings: parameter, then client profile, then default ---
$clientProfile = $null
if ($ProfilePath) { $clientProfile = Import-PTCCClientProfile -Path $ProfilePath }
if (-not $AdminUrl) {
    $AdminUrl = [string](Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Tenant.AdminUrl' -Required -ParameterName 'AdminUrl' -Pattern '^https://[^/]+-admin\.sharepoint\.com/?$')
}
if (-not $OutputPath) {
    $OutputPath = [string](Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Paths.LocalOutputRoot' -Default (Get-Location).ProviderPath)
}
$OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if (-not (Test-Path -LiteralPath $OutputPath)) { $null = New-Item -Path $OutputPath -ItemType Directory -Force }

$timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$logFile = Join-Path -Path $OutputPath -ChildPath "TeamsChannelCheck_$timestamp.log"
$csvFile = Join-Path -Path $OutputPath -ChildPath "TeamsChannelCheck_$timestamp.csv"
$csvParams = @{ Encoding = 'UTF8' }
if ($PSVersionTable.PSEdition -eq 'Desktop') { $csvParams['NoTypeInformation'] = $true }

function Write-PTCCLog {
    param([Parameter(Mandatory)][string]$Message)
    $line = '[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
    Add-Content -LiteralPath $logFile -Value $line -Encoding UTF8 -WhatIf:$false
    Write-Information -MessageData $line
}

$null = Start-Transcript -Path (Join-Path -Path $OutputPath -ChildPath "Transcript_$timestamp.log") -Append
$exitCode = 0
try {
    Write-PTCCLog -Message "$ScriptName v$ScriptVersion starting"
    # One-pass block: 'break' leaves it early with $exitCode set (return would skip the exit code).
    do {

        # --- Site list ---
        if ($PSCmdlet.ParameterSetName -eq 'FromCsv') {
            $imported = @(Import-Csv -LiteralPath $InputCsv)
            if ($imported.Count -eq 0 -or $imported[0].PSObject.Properties.Name -notcontains 'Url') {
                Write-Warning -Message "Input CSV must contain a 'Url' column with at least one row: $InputCsv"
                $exitCode = 2
                break
            }
            $SiteUrl = @($imported | ForEach-Object -Process { [string]$_.Url })
        }
        $SiteUrl = @($SiteUrl | ForEach-Object -Process { ([string]$_).Trim() } | Where-Object -FilterScript { $_ })
        if ($SiteUrl.Count -eq 0) {
            Write-Warning -Message 'No site URLs to check.'
            $exitCode = 2
            break
        }

        # --- Connect ---
        try {
            if (-not (Get-Module -ListAvailable -Name Microsoft.Online.SharePoint.PowerShell)) {
                throw 'Microsoft.Online.SharePoint.PowerShell module not found. Install with: Install-Module Microsoft.Online.SharePoint.PowerShell -Scope CurrentUser'
            }
            Import-Module -Name Microsoft.Online.SharePoint.PowerShell -ErrorAction Stop
            Write-PTCCLog -Message "Connecting to $AdminUrl"
            Connect-SPOService -Url $AdminUrl
        }
        catch {
            Write-Warning -Message "Failed to connect to SharePoint Online: $($_.Exception.Message)"
            $exitCode = 1
            break
        }

        if ($ResolveTeamName -and -not (Get-Command -Name Get-UnifiedGroup -ErrorAction SilentlyContinue)) {
            Write-Warning -Message 'Get-UnifiedGroup not found. Connect to Exchange Online first (Connect-ExchangeOnline). Continuing without team name resolution.'
            $ResolveTeamName = $false
        }

        # --- Check each site ---
        $results = [System.Collections.Generic.List[object]]::new()
        $queue = [System.Collections.Generic.Queue[string]]::new()
        foreach ($url in $SiteUrl) { $queue.Enqueue($url) }
        Write-PTCCLog -Message "Checking $($queue.Count) site(s) for Teams channel association"

        while ($queue.Count -gt 0) {
            $url = $queue.Dequeue()
            $record = [ordered]@{
                Url                     = $url
                Title                   = $null
                Template                = $null
                IsTeamsConnected        = $null
                IsTeamsChannelConnected = $null
                TeamsChannelType        = $null
                RelatedGroupId          = $null
                TeamName                = $null
                Status                  = $null
            }
            try {
                $site = Get-SPOSite -Identity $url -Detailed -ErrorAction Stop
                foreach ($name in @('Title', 'Template', 'IsTeamsConnected', 'IsTeamsChannelConnected', 'TeamsChannelType', 'RelatedGroupId')) {
                    $record[$name] = Get-PTCCRowValue -Row $site -Column $name
                }
                $record.Status = 'OK'

                $groupId = $record.RelatedGroupId
                if ($ResolveTeamName -and $groupId -and ([string]$groupId) -ne [string][guid]::Empty) {
                    try {
                        $group = Get-UnifiedGroup -Identity ([string]$groupId) -ErrorAction Stop
                        $record.TeamName = Get-PTCCRowValue -Row $group -Column 'DisplayName'
                    }
                    catch {
                        Write-Warning -Message "Could not resolve team name for $url : $($_.Exception.Message)"
                    }
                }
                Write-PTCCLog -Message "Checked $url -> TeamsChannelType=$($record.TeamsChannelType) Template=$($record.Template)"
            }
            catch {
                $record.Status = "ERROR: $($_.Exception.Message)"
                Write-Warning -Message "Failed to check $url : $($_.Exception.Message)"
            }
            $results.Add([pscustomobject]$record)
        }

        try {
            $results | Export-Csv -LiteralPath $csvFile @csvParams
            Write-PTCCLog -Message "Report written to $csvFile"
        }
        catch {
            Write-Warning -Message "Failed to export CSV: $($_.Exception.Message)"
            $exitCode = 1
        }

        $privateCount = @($results | Where-Object -FilterScript { $_.TeamsChannelType -eq 'Private' }).Count
        $sharedCount = @($results | Where-Object -FilterScript { $_.TeamsChannelType -eq 'Shared' }).Count
        $errorCount = @($results | Where-Object -FilterScript { ([string]$_.Status) -like 'ERROR*' }).Count
        if ($errorCount -gt 0) { $exitCode = 1 }

        Write-Information -MessageData ''
        Write-Information -MessageData '===== Summary ====='
        Write-Information -MessageData "Total sites checked : $($results.Count)"
        Write-Information -MessageData "Private channels    : $privateCount"
        Write-Information -MessageData "Shared channels     : $sharedCount"
        Write-Information -MessageData "Errors              : $errorCount"
        Write-Information -MessageData "CSV report          : $csvFile"
        Write-Information -MessageData "$ScriptName v$ScriptVersion complete."
    } while ($false)
}
finally {
    $null = Stop-Transcript
}
exit $exitCode

# End of Script
