#Requires -Version 5.1

<#
.SYNOPSIS
    Pushes locally corrected migration batch files back onto the exact server and path they came
    from, backing up each original first.

.DESCRIPTION
    Batch-rewriting scripts (for example Sync-PTCCBatchDestinations.ps1, or a missing-site rebuild
    run with updated batches) only write corrected batch files locally, plus a manifest. This
    script is the step that puts those files back on the migration servers.

    HOW IT FINDS THE REMOTE PATH
    A manifest (UpdatedBatchesManifest_*.csv or SyncedBatchesManifest_*.csv) has ServerLabel,
    FolderName and OriginalBatchFile (a bare file name such as "Batch51.csv"), not the full path on
    the server. The script matches each manifest row by ServerLabel + FolderName + BatchFile against
    -BatchSiteURLs (a batch site URL export whose rows carry a RemotePath column: the exact original
    path on the exact original server) to find where each corrected file goes.

    SAFETY
      - The remote original is always copied into a Backups\ subfolder next to it on that server
        before it is overwritten.
      - -WhatIf / -Confirm are supported; under -WhatIf nothing on any server is touched (the local
        results CSV is still written, with Status WouldPush).
      - A row whose RemotePath cannot be found in -BatchSiteURLs is skipped and reported, never
        guessed.
      - Servers listed in -ReadOnlyServers (or Servers.ReadOnlyServers in the client profile), for
        example servers where policy blocks writes, are skipped with a warning.

.PARAMETER ManifestFile
    Manifest CSV or XLSX with ServerLabel, FolderName, OriginalBatchFile and a local corrected-file
    path column (UpdatedBatchLocalPath or SyncedBatchPath).

.PARAMETER BatchSiteURLs
    Batch site URL export (.xlsx or .csv) with ServerLabel, FolderName, BatchFile and RemotePath
    columns, used to find each row's exact remote path.

.PARAMETER ServerInventory
    Server inventory (.xlsx or .csv) with FQDN and optional Label and Skip columns, used to find
    each ServerLabel's FQDN for the WinRM session. Default: Paths.ServerInventory from the client
    profile, else $HOME\Documents\Servers\servers_inventory.xlsx

.PARAMETER WinRmCredential
    Credential for the WinRM sessions. Prompted for if omitted.

.PARAMETER ReadOnlyServers
    Comma-separated server labels to treat as read-only (skipped with a warning). Default:
    Servers.ReadOnlyServers from the client profile, else none.

.PARAMETER ProfilePath
    Optional client profile (.psd1, profile format 1) supplying Paths.ServerInventory and
    Servers.ReadOnlyServers.

.PARAMETER OutputRoot
    Folder for the results CSV. Default: the folder of -ManifestFile.

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    .\Push-PTCCBatchesToServers.ps1 -ManifestFile '.\UpdatedBatches\UpdatedBatchesManifest_20260101_120000.csv' -BatchSiteURLs '.\BatchSiteURLs_20260101_110000.xlsx' -WhatIf

    Always preview first: shows which files would be pushed where.

.EXAMPLE
    .\Push-PTCCBatchesToServers.ps1 -ManifestFile '.\UpdatedBatches\UpdatedBatchesManifest_20260101_120000.csv' -BatchSiteURLs '.\BatchSiteURLs_20260101_110000.xlsx' -ProfilePath 'C:\Data\Contoso\ClientProfile.psd1'

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 or PowerShell 7 (ImportExcel for .xlsx inputs); WinRM
                  enabled on each target server

    Writes to migration servers (backup, then overwrite). Treat it like any other production write:
    preview with -WhatIf, then run.

    Changelog
    2.0.0 (2026-12-09) Renamed from Push-BatchesToServers.ps1 (ProteconCorp, LLC naming) and made
                       client-neutral: the read-only server list no longer defaults to two of one
                       client's servers (it comes from -ReadOnlyServers or the client profile), and
                       the server inventory path can come from the profile. Input paths are resolved
                       without Resolve-Path, which returned nothing under -WhatIf (the preview could
                       not read its own inputs); the results CSV is written under -WhatIf too. Strict
                       mode, -Version/-v, Write-Information/Write-Warning instead of Write-Host,
                       exit code 1 when any push fails, labelled attribution block.
    Earlier versions were client-specific; their history is kept in the client project
    records, not in this script.
#>

[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$ManifestFile,

    [Parameter(Mandatory, ParameterSetName = 'Run')]
    [ValidateScript({ Test-Path -LiteralPath $_ -PathType Leaf })]
    [string]$BatchSiteURLs,

    [Parameter(ParameterSetName = 'Run')]
    [string]$ServerInventory,

    [Parameter(ParameterSetName = 'Run')]
    [System.Management.Automation.PSCredential]$WinRmCredential,

    [Parameter(ParameterSetName = 'Run')]
    [string]$ReadOnlyServers,

    [Parameter(ParameterSetName = 'Run')]
    [string]$ProfilePath,

    [Parameter(ParameterSetName = 'Run')]
    [string]$OutputRoot,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$ScriptName = 'Push-PTCCBatchesToServers'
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

function Write-PTCCLog {
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Message, [ValidateSet('INFO', 'WARN', 'ERROR', 'SUCCESS')][string]$Level = 'INFO')
    $line = '[{0}] [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    if ($Level -eq 'WARN') { Write-Warning -Message $line } else { Write-Information -MessageData $line }
}

function Get-PTCCRowValue {
    param([AllowNull()][object]$Row, [Parameter(Mandatory)][string]$Column)
    if ($null -eq $Row) { return $null }
    if ($Row.PSObject.Properties.Name -contains $Column) { return $Row.$Column }
    return $null
}

function Import-PTCCTable {
    param([Parameter(Mandatory)][string]$Path)
    $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($extension -eq '.xlsx') {
        if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
            throw 'ImportExcel module not found. Install with: Install-Module ImportExcel -Scope CurrentUser'
        }
        Import-Module -Name ImportExcel -ErrorAction Stop
        return @(Import-Excel -Path $Path)
    }
    return @(Import-Csv -LiteralPath $Path)
}

Write-PTCCLog -Message "$ScriptName v$ScriptVersion starting$(if ($WhatIfPreference) { ' (WhatIf: nothing on the servers is changed)' })"

# Client values: a parameter wins; otherwise the client profile, then the generic default.
$clientProfile = $null
if ($ProfilePath) { $clientProfile = Import-PTCCClientProfile -Path $ProfilePath }
if (-not $ServerInventory) {
    $ServerInventory = [string](Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Paths.ServerInventory' -Default (Join-Path -Path $HOME -ChildPath 'Documents\Servers\servers_inventory.xlsx'))
}
if (-not $PSBoundParameters.ContainsKey('ReadOnlyServers')) {
    $ReadOnlyServers = (@(Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Servers.ReadOnlyServers' -Default @()) -join ',')
}

# Resolve paths directly (Resolve-Path returns nothing under -WhatIf).
$ManifestFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ManifestFile)
$BatchSiteURLs = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($BatchSiteURLs)
$ServerInventory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ServerInventory)
if (-not $OutputRoot) { $OutputRoot = Split-Path -Path $ManifestFile -Parent }
$OutputRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputRoot)
$savedWhatIf = $WhatIfPreference
$WhatIfPreference = $false
try { if (-not (Test-Path -LiteralPath $OutputRoot)) { $null = New-Item -Path $OutputRoot -ItemType Directory -Force } }
finally { $WhatIfPreference = $savedWhatIf }

$readOnlySet = @($ReadOnlyServers -split ',' | ForEach-Object -Process { $_.Trim().ToUpperInvariant() } | Where-Object -FilterScript { $_ })
if ($readOnlySet.Count -gt 0) { Write-PTCCLog -Message "Read-only servers (skipped): $($readOnlySet -join ', ')" }

# ---------------------------------------------------------------------------
# LOAD MANIFEST + BATCH SITE URLS, RESOLVE THE REMOTE PATH PER MANIFEST ROW
# ---------------------------------------------------------------------------
try {
    $manifestRows = @(Import-PTCCTable -Path $ManifestFile)
}
catch {
    Write-PTCCLog -Message "Failed to read -ManifestFile: $($_.Exception.Message)" -Level ERROR
    exit 2
}
Write-PTCCLog -Message "Loaded $($manifestRows.Count) row(s) from manifest."

$localPathProp = if ($manifestRows.Count -gt 0 -and $manifestRows[0].PSObject.Properties.Name -contains 'UpdatedBatchLocalPath') {
    'UpdatedBatchLocalPath'
}
elseif ($manifestRows.Count -gt 0 -and $manifestRows[0].PSObject.Properties.Name -contains 'SyncedBatchPath') {
    'SyncedBatchPath'
}
else {
    Write-PTCCLog -Message 'Manifest has neither an UpdatedBatchLocalPath nor a SyncedBatchPath column (unrecognized manifest shape).' -Level ERROR
    exit 2
}

try {
    $siteRows = @(Import-PTCCTable -Path $BatchSiteURLs)
}
catch {
    Write-PTCCLog -Message "Failed to read -BatchSiteURLs: $($_.Exception.Message)" -Level ERROR
    exit 2
}

$remotePathLookup = @{}
foreach ($r in $siteRows) {
    $key = '{0}|{1}|{2}' -f (Get-PTCCRowValue -Row $r -Column 'ServerLabel'), (Get-PTCCRowValue -Row $r -Column 'FolderName'), (Get-PTCCRowValue -Row $r -Column 'BatchFile')
    if (-not $remotePathLookup.ContainsKey($key)) { $remotePathLookup[$key] = [string](Get-PTCCRowValue -Row $r -Column 'RemotePath') }
}

# ---------------------------------------------------------------------------
# LOAD SERVER INVENTORY (FQDN lookup)
# ---------------------------------------------------------------------------
$fqdnByLabel = @{}
if (Test-Path -LiteralPath $ServerInventory -PathType Leaf) {
    try {
        foreach ($r in @(Import-PTCCTable -Path $ServerInventory)) {
            $fqdnValue = ([string](Get-PTCCRowValue -Row $r -Column 'FQDN')).Trim()
            if (-not $fqdnValue) { continue }
            $labelValue = ([string](Get-PTCCRowValue -Row $r -Column 'Label')).Trim()
            $label = if ($labelValue) { $labelValue } else { $fqdnValue.Split('.')[0] }
            $fqdnByLabel[$label] = $fqdnValue
        }
        Write-PTCCLog -Message "Loaded $($fqdnByLabel.Count) server(s) from inventory."
    }
    catch {
        Write-PTCCLog -Message "Failed to read -ServerInventory: $($_.Exception.Message)" -Level ERROR
        exit 2
    }
}
else {
    Write-PTCCLog -Message "Server inventory not found: $ServerInventory" -Level ERROR
    exit 2
}

if (-not $WinRmCredential -and -not $WhatIfPreference) {
    $WinRmCredential = Get-Credential -Message 'Enter WinRM credential for remote servers'
}

$pushRemoteBlock = {
    param([string]$RemotePath, [string]$Content)
    $out = @{ Success = $false; Message = ''; BackupPath = '' }
    try {
        if (-not (Test-Path -LiteralPath $RemotePath)) {
            $out.Message = "Remote path does not exist: $RemotePath"
            return $out
        }
        $dir = Split-Path -Path $RemotePath -Parent
        $backupDir = Join-Path -Path $dir -ChildPath 'Backups'
        if (-not (Test-Path -LiteralPath $backupDir)) { $null = New-Item -Path $backupDir -ItemType Directory -Force }
        $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
        $backupName = '{0}_backup_{1}{2}' -f [System.IO.Path]::GetFileNameWithoutExtension($RemotePath), $stamp, [System.IO.Path]::GetExtension($RemotePath)
        $backupPath = Join-Path -Path $backupDir -ChildPath $backupName
        Copy-Item -LiteralPath $RemotePath -Destination $backupPath -Force
        Set-Content -LiteralPath $RemotePath -Value $Content -Encoding UTF8 -Force
        $out.Success = $true
        $out.BackupPath = $backupPath
        return $out
    }
    catch {
        $out.Message = "$_"
        return $out
    }
}

$results = New-Object -TypeName System.Collections.Generic.List[object]
$counters = @{ Pushed = 0; WouldPush = 0; SkippedReadOnly = 0; SkippedNoRemotePath = 0; Failed = 0 }
$sessions = @{}

try {
    foreach ($row in $manifestRows) {
        $label = ([string](Get-PTCCRowValue -Row $row -Column 'ServerLabel')).Trim()
        $folder = ([string](Get-PTCCRowValue -Row $row -Column 'FolderName')).Trim()
        $origFile = ([string](Get-PTCCRowValue -Row $row -Column 'OriginalBatchFile')).Trim()
        $localPath = ([string](Get-PTCCRowValue -Row $row -Column $localPathProp)).Trim()

        $key = "$label|$folder|$origFile"
        $remotePath = if ($remotePathLookup.ContainsKey($key)) { $remotePathLookup[$key] } else { '' }

        if (-not $remotePath) {
            Write-PTCCLog -Message "No RemotePath found in -BatchSiteURLs for $key -- skipped, not guessed." -Level WARN
            $counters.SkippedNoRemotePath++
            $results.Add([PSCustomObject]@{ ServerLabel = $label; FolderName = $folder; OriginalBatchFile = $origFile; RemotePath = ''; Status = 'SkippedNoRemotePath'; Detail = '' })
            continue
        }

        if ($readOnlySet -contains $label.ToUpperInvariant()) {
            Write-PTCCLog -Message "$label is read-only (-ReadOnlyServers) -- skipping push for $origFile." -Level WARN
            $counters.SkippedReadOnly++
            $results.Add([PSCustomObject]@{ ServerLabel = $label; FolderName = $folder; OriginalBatchFile = $origFile; RemotePath = $remotePath; Status = 'SkippedReadOnly'; Detail = '' })
            continue
        }

        if (-not $localPath -or -not (Test-Path -LiteralPath $localPath -PathType Leaf)) {
            Write-PTCCLog -Message "Local corrected file not found: $localPath -- skipped." -Level WARN
            $counters.Failed++
            $results.Add([PSCustomObject]@{ ServerLabel = $label; FolderName = $folder; OriginalBatchFile = $origFile; RemotePath = $remotePath; Status = 'LocalFileMissing'; Detail = $localPath })
            continue
        }

        $fqdn = if ($fqdnByLabel.ContainsKey($label)) { $fqdnByLabel[$label] } else { $null }
        if (-not $fqdn) {
            Write-PTCCLog -Message "No FQDN found in -ServerInventory for label '$label' -- skipped." -Level WARN
            $counters.Failed++
            $results.Add([PSCustomObject]@{ ServerLabel = $label; FolderName = $folder; OriginalBatchFile = $origFile; RemotePath = $remotePath; Status = 'NoFqdnFound'; Detail = '' })
            continue
        }

        if ($PSCmdlet.ShouldProcess("$fqdn : $remotePath", "Back up original, then overwrite with $localPath")) {
            try {
                if (-not $sessions.ContainsKey($fqdn)) {
                    $sessions[$fqdn] = New-PSSession -ComputerName $fqdn -Credential $WinRmCredential -Authentication Negotiate -ErrorAction Stop
                }
                $content = Get-Content -LiteralPath $localPath -Raw
                $pushResult = Invoke-Command -Session $sessions[$fqdn] -ScriptBlock $pushRemoteBlock -ArgumentList $remotePath, $content

                if ($pushResult.Success) {
                    Write-PTCCLog -Message "Pushed to $fqdn : $remotePath (backup: $($pushResult.BackupPath))" -Level SUCCESS
                    $counters.Pushed++
                    $results.Add([PSCustomObject]@{ ServerLabel = $label; FolderName = $folder; OriginalBatchFile = $origFile; RemotePath = $remotePath; Status = 'Pushed'; Detail = $pushResult.BackupPath })
                }
                else {
                    Write-PTCCLog -Message "Failed to push to $fqdn : $remotePath -- $($pushResult.Message)" -Level ERROR
                    $counters.Failed++
                    $results.Add([PSCustomObject]@{ ServerLabel = $label; FolderName = $folder; OriginalBatchFile = $origFile; RemotePath = $remotePath; Status = 'Failed'; Detail = $pushResult.Message })
                }
            }
            catch {
                Write-PTCCLog -Message "Failed to push to $fqdn : $remotePath -- $($_.Exception.Message)" -Level ERROR
                $counters.Failed++
                $results.Add([PSCustomObject]@{ ServerLabel = $label; FolderName = $folder; OriginalBatchFile = $origFile; RemotePath = $remotePath; Status = 'Failed'; Detail = $_.Exception.Message })
            }
        }
        else {
            $counters.WouldPush++
            $results.Add([PSCustomObject]@{ ServerLabel = $label; FolderName = $folder; OriginalBatchFile = $origFile; RemotePath = $remotePath; Status = 'WouldPush'; Detail = "$fqdn <- $localPath" })
        }
    }
}
finally {
    foreach ($s in $sessions.Values) { Remove-PSSession -Session $s -ErrorAction SilentlyContinue }
}

$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$resultPath = Join-Path -Path $OutputRoot -ChildPath "PushResults_$stamp.csv"
$csvParams = @{ LiteralPath = $resultPath; Encoding = 'UTF8' }
if ($PSVersionTable.PSEdition -eq 'Desktop') { $csvParams['NoTypeInformation'] = $true }
$savedWhatIf = $WhatIfPreference
$WhatIfPreference = $false
try { $results | Export-Csv @csvParams }
finally { $WhatIfPreference = $savedWhatIf }
Write-PTCCLog -Message "Push results written: $resultPath" -Level SUCCESS

Write-PTCCLog -Message '=== PUSH SUMMARY ==='
Write-PTCCLog -Message ('Pushed successfully       : {0}' -f $counters.Pushed)
if ($counters.WouldPush -gt 0) { Write-PTCCLog -Message ('Would push (WhatIf)       : {0}' -f $counters.WouldPush) }
Write-PTCCLog -Message ('Skipped (read-only server): {0}' -f $counters.SkippedReadOnly)
Write-PTCCLog -Message ('Skipped (no RemotePath)   : {0}' -f $counters.SkippedNoRemotePath)
Write-PTCCLog -Message ('Failed                    : {0}' -f $counters.Failed)
if ($counters.Pushed -gt 0) { Write-PTCCLog -Message 'Every overwritten remote file was backed up first into a Backups\ subfolder next to it on that server.' }
Write-PTCCLog -Message "$ScriptName v$ScriptVersion complete."
if ($counters.Failed -gt 0) { exit 1 }

# End of Script
