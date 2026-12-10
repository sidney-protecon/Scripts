<#
.SYNOPSIS
    Read-only inventory of ProteconCorp, LLC files and traces on a client's migration servers, for the
    project close-out clean-up.

.DESCRIPTION
    Lists, per server and per migration account, everything the clean-up has to decide on: scripts,
    stored passwords, browser profiles, run inputs, transcripts and logs, run state, collected copies,
    evidence for the client, command history, per-account modules, AppData, Temp, Recycle Bin, scheduled
    tasks, stored Windows credentials, non-standard folders at the root of each fixed drive (for example
    a LinkFixing folder on C:\) and extra paths you name.

    Every row gets a category and a proposed action:
      HandOver   - evidence the client keeps; copied into the hand-over package, removed after receipt
      Remove     - ours, removed at close-out
      RemoveLast - needed by the clean-up itself (stored passwords, this tool's output); removed at the end
      Review     - needs a decision (by the account's owner for accounts you do not own)
      Report     - information only (client software, other profiles); not removed by the clean-up

    NOTHING IS CHANGED ON ANY SERVER. The script only reads. It writes its own output files on the
    computer it runs on, under -OutputRoot (Inventory\<RunId>\). Those files hold paths, account names
    and file names: keep them local and never send them to the client.

    Each remote account is reached through PowerShell remoting as that account, with its stored password
    from the credential cache (the same cache the deployment and status tools use). An account with no
    stored password is asked for one; that password is used for this run only and is never saved.
    The account running the script is scanned locally.

    Remote sessions run Windows PowerShell 5.1, so the scan block is written to run in 5.1 and 7.

.PARAMETER ProfilePath
    Client profile (ClientProfile.psd1, ProfileFormat 1). Supplies the server/account list
    (Servers.Accounts), logon domain, credential cache, output root, content patterns, script-name
    pattern and extra paths (Cleanup section).

.PARAMETER Owner
    Which accounts to inventory, by owner as named in the profile (for example Alex, Sam).
    Default: every owner in the profile.

.PARAMETER Server
    Only these servers (names as in the profile). Default: all servers of the selected owners.

.PARAMETER ExtraPath
    Extra folders to inventory on every server, in addition to the profile's Cleanup.ExtraPaths.

.PARAMETER OutputRoot
    Local output root. Default: profile Cleanup.OutputRoot.

.PARAMETER AccountCacheFolder
    Folder with the stored (encrypted) account passwords. Default: profile Cleanup.CredentialCache.

.PARAMETER SkipContentScan
    Do not read text files in non-standard drive folders for ProteconCorp, LLC markers.

.PARAMETER MaxFilesPerRoot
    Stop listing a folder tree after this many files (reported as Truncated). Default 200000.

.PARAMETER Version
    Show the script version and stop.

.EXAMPLE
    & "$HOME\Documents\Migration\Get-PTCCServerCleanupInventory.ps1" -ProfilePath "$HOME\Documents\Migration\ClientProfile.psd1"

    Inventories all accounts of all owners in the profile.

.EXAMPLE
    & "$HOME\Documents\Migration\Get-PTCCServerCleanupInventory.ps1" -ProfilePath "$HOME\Documents\Migration\ClientProfile.psd1" -Owner Alex -Server SERVER01

    Inventories only Alex's account on one server (a quick pilot).

.EXAMPLE
    & "$HOME\Documents\Migration\Get-PTCCServerCleanupInventory.ps1" -Version

.NOTES
    Name        : Get-PTCCServerCleanupInventory
    Version     : 1.0.1
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written authorization from ProteconCorp, LLC.
    Updated     : 2026-12-10

    Shell   : PowerShell 7 on the computer running it; remote scan block compatible with Windows PowerShell 5.1.
    Exit    : 0 all targets read; 2 input or profile problem; 3 some targets failed, were truncated or skipped.

    Changelog
    1.0.1 (2026-12-10) Help only, no code change, so the script can be published: the single-server
                       example uses the placeholder SERVER01 instead of a client server name; owner
                       examples use placeholder names; the Review action names the account owner
                       instead of a person; notes in the labelled layout (Assisted by, Copyright,
                       Licence, Updated); #Requires moved below the help block so Get-Help shows
                       the help and examples.
    1.0.0 (2026-12-04) First version. Read-only inventory by owner/server/account; classification into
                       HandOver/Remove/RemoveLast/Review/Report; SHA-256 for scripts and evidence;
                       stored-password detection; collapsed browser profiles; command-history sensitive-line
                       count (no content returned); per-account modules; AppData, Temp, Recycle Bin summaries;
                       non-standard drive-root folders with optional content markers; scheduled tasks and
                       stored Windows credentials (names only); identity check per target (fail closed);
                       per-target query health; atomic output writes; inventory hash in RunInfo.json.
#>
#Requires -Version 7.0
[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(ParameterSetName = 'Run')]
    [string]$ProfilePath,

    [Parameter(ParameterSetName = 'Run')]
    [ValidateNotNullOrEmpty()]
    [string[]]$Owner,

    [Parameter(ParameterSetName = 'Run')]
    [ValidateNotNullOrEmpty()]
    [string[]]$Server,

    [Parameter(ParameterSetName = 'Run')]
    [string[]]$ExtraPath = @(),

    [Parameter(ParameterSetName = 'Run')]
    [string]$OutputRoot,

    [Parameter(ParameterSetName = 'Run')]
    [string]$AccountCacheFolder,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$SkipContentScan,

    [Parameter(ParameterSetName = 'Run')]
    [ValidateRange(1000, 2000000)]
    [int]$MaxFilesPerRoot = 200000,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:ScriptName = 'Get-PTCCServerCleanupInventory'
$script:ScriptVersion = '1.0.1'

if ($Version) {
    Write-Output -InputObject ('{0} {1}' -f $script:ScriptName, $script:ScriptVersion)
    exit 0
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

#region Scan block (runs on each target; Windows PowerShell 5.1 compatible; read-only)
$script:ScanBlock = {
    param([hashtable]$Spec)
    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Stop'

    $rows = New-Object -TypeName 'System.Collections.Generic.List[object]'
    $health = New-Object -TypeName 'System.Collections.Generic.List[object]'
    $state = @{ ContentBytes = [long]0 }
    $profileDir = [Environment]::GetFolderPath('UserProfile')
    $localAppData = Join-Path -Path $profileDir -ChildPath 'AppData\Local'
    $roamingAppData = Join-Path -Path $profileDir -ChildPath 'AppData\Roaming'

    function Add-HealthRow {
        param([string]$Query, [string]$Result, [string]$Detail)
        $health.Add([pscustomobject]@{ Query = $Query; Result = $Result; Detail = $Detail })
    }

    function ConvertTo-IsoText {
        param([datetime]$Value)
        if ($Value -eq [datetime]::MinValue) { return '' }
        return $Value.ToString('o')
    }

    function ConvertTo-InventoryRow {
        param(
            [string]$Scope, [string]$Kind, [string]$Path, [string]$Name, [string]$Extension = '',
            [long]$Bytes = -1, [long]$FileCount = -1, [datetime]$LastWriteUtc = [datetime]::MinValue,
            [string]$Sha256 = '', [string]$Signature = '', [string]$Note = ''
        )
        [pscustomobject]@{
            Scope = $Scope; Kind = $Kind; Path = $Path; Name = $Name; Extension = $Extension
            Bytes = $Bytes; FileCount = $FileCount; LastWriteUtc = (ConvertTo-IsoText -Value $LastWriteUtc)
            Sha256 = $Sha256; Signature = $Signature; Note = $Note
        }
    }

    function Get-FolderTotal {
        param([string]$Path)
        $count = [long]0; $bytes = [long]0; $last = [datetime]::MinValue; $errors = 0
        $stack = New-Object -TypeName 'System.Collections.Generic.Stack[string]'
        $stack.Push($Path)
        while ($stack.Count -gt 0) {
            $dir = $stack.Pop()
            $entries = $null
            try { $entries = (New-Object -TypeName 'System.IO.DirectoryInfo' -ArgumentList $dir).GetFileSystemInfos() }
            catch { $errors++; continue }
            foreach ($entry in $entries) {
                if ($entry -is [System.IO.DirectoryInfo]) {
                    if (-not ($entry.Attributes -band [System.IO.FileAttributes]::ReparsePoint)) { $stack.Push($entry.FullName) }
                }
                else {
                    $count++; $bytes += $entry.Length
                    if ($entry.LastWriteTimeUtc -gt $last) { $last = $entry.LastWriteTimeUtc }
                }
            }
        }
        [pscustomobject]@{ Count = $count; Bytes = $bytes; LastWriteUtc = $last; Errors = $errors }
    }

    function Get-FileFact {
        param([System.IO.FileInfo]$File, [string]$Scope)
        $sha = ''; $sig = ''
        $ext = $File.Extension.ToLowerInvariant()
        $wantHash = ($Spec.HashExtensions -contains $ext) -or ($File.FullName -match $Spec.HashPathPattern)
        if ($wantHash -and $File.Length -le $Spec.HashMaxBytes) {
            try { $sha = (Get-FileHash -LiteralPath $File.FullName -Algorithm SHA256).Hash }
            catch { $sha = 'Unreadable' }
        }
        if ($ext -eq '.xml' -and $File.Length -le 65536) {
            try {
                $text = [System.IO.File]::ReadAllText($File.FullName)
                if ($text -match 'System\.Management\.Automation\.PSCredential') { $sig = 'PSCredential' }
            }
            catch { $sig = 'Unreadable' }
        }
        if ($Scope -eq 'Profile\CommandHistory') {
            try {
                $hits = @([System.IO.File]::ReadAllLines($File.FullName) | Where-Object -FilterScript { $_ -match $Spec.HistoryPattern }).Count
                $sig = 'HistorySensitiveLines:' + $hits
            }
            catch { $sig = 'Unreadable' }
        }
        $contentScope = ($Scope -like 'Machine\*') -or ($Scope -like 'Extra\*')
        if ($Spec.ContentScan -and $contentScope -and $sig -eq '' -and ($Spec.TextExtensions -contains $ext) -and
            $File.Length -le $Spec.ContentMaxBytes -and $state.ContentBytes -lt $Spec.ContentBudgetBytes) {
            try {
                $text = [System.IO.File]::ReadAllText($File.FullName)
                $state.ContentBytes += $File.Length
                $found = @(foreach ($pattern in $Spec.ContentPatterns) { if ($text -match [regex]::Escape($pattern)) { $pattern } })
                if ($found.Count -gt 0) { $sig = 'Content:' + ($found -join '|') }
            }
            catch { $sig = 'Unreadable' }
        }
        [pscustomobject]@{ Sha256 = $sha; Signature = $sig }
    }

    function Invoke-Walk {
        param([string]$Root, [string]$Scope, [string[]]$SkipPath = @())
        if (-not [System.IO.Directory]::Exists($Root)) { Add-HealthRow -Query "List $Scope" -Result 'NotFound' -Detail $Root; return }
        $stack = New-Object -TypeName 'System.Collections.Generic.Stack[string]'
        $stack.Push($Root)
        $files = 0; $truncated = $false; $unreadable = 0
        while ($stack.Count -gt 0 -and -not $truncated) {
            $dir = $stack.Pop()
            $entries = $null
            try { $entries = (New-Object -TypeName 'System.IO.DirectoryInfo' -ArgumentList $dir).GetFileSystemInfos() }
            catch { $unreadable++; Add-HealthRow -Query "List $Scope" -Result 'Unreadable' -Detail $dir; continue }
            foreach ($entry in $entries) {
                if ($entry -is [System.IO.DirectoryInfo]) {
                    if ($entry.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
                        $rows.Add((ConvertTo-InventoryRow -Scope $Scope -Kind 'Link' -Path $entry.FullName -Name $entry.Name -LastWriteUtc $entry.LastWriteTimeUtc -Note 'Link not followed'))
                        continue
                    }
                    if ($SkipPath -contains $entry.FullName) { continue }
                    if ($Spec.CollapseDirNames -contains $entry.Name) {
                        $total = Get-FolderTotal -Path $entry.FullName
                        $rows.Add((ConvertTo-InventoryRow -Scope $Scope -Kind 'Folder' -Path $entry.FullName -Name $entry.Name -Bytes $total.Bytes -FileCount $total.Count -LastWriteUtc $total.LastWriteUtc -Note ('Folder listed as one row; unreadable subfolders: ' + $total.Errors)))
                        continue
                    }
                    $stack.Push($entry.FullName)
                }
                else {
                    $files++
                    if ($files -gt $Spec.MaxFilesPerRoot) { $truncated = $true; break }
                    $fact = Get-FileFact -File $entry -Scope $Scope
                    $rows.Add((ConvertTo-InventoryRow -Scope $Scope -Kind 'File' -Path $entry.FullName -Name $entry.Name -Extension $entry.Extension -Bytes $entry.Length -FileCount 1 -LastWriteUtc $entry.LastWriteTimeUtc -Sha256 $fact.Sha256 -Signature $fact.Signature))
                }
            }
        }
        if ($truncated) { Add-HealthRow -Query "List $Scope" -Result 'Truncated' -Detail ('{0}: stopped after {1} files' -f $Root, $Spec.MaxFilesPerRoot) }
        else { Add-HealthRow -Query "List $Scope" -Result 'OK' -Detail ('{0}: {1} files, {2} unreadable folders' -f $Root, $files, $unreadable) }
    }

    function Add-FolderSummary {
        param([string]$Path, [string]$Scope, [string]$Kind, [string]$Note = '')
        if (-not [System.IO.Directory]::Exists($Path)) { Add-HealthRow -Query "Summary $Scope" -Result 'NotFound' -Detail $Path; return }
        $total = Get-FolderTotal -Path $Path
        $rows.Add((ConvertTo-InventoryRow -Scope $Scope -Kind $Kind -Path $Path -Name (Split-Path -Path $Path -Leaf) -Bytes $total.Bytes -FileCount $total.Count -LastWriteUtc $total.LastWriteUtc -Note $Note))
        Add-HealthRow -Query "Summary $Scope" -Result 'OK' -Detail ('{0}: {1} files, {2} unreadable folders' -f $Path, $total.Count, $total.Errors)
    }

    $context = [pscustomobject]@{
        Computer   = $env:COMPUTERNAME
        User       = ('{0}\{1}' -f $env:USERDOMAIN, $env:USERNAME)
        UserName   = $env:USERNAME
        Profile    = $profileDir
        PSVersion  = $PSVersionTable.PSVersion.ToString()
        PSEdition  = $(if ($PSVersionTable.ContainsKey('PSEdition')) { [string]$PSVersionTable.PSEdition } else { 'Desktop' })
        TimeZone   = [System.TimeZoneInfo]::Local.Id
        StartedUtc = [datetime]::UtcNow.ToString('o')
    }

    # 1. Profile folders, file by file (module folders summarised separately)
    $moduleDirs = @(
        (Join-Path -Path $profileDir -ChildPath 'Documents\PowerShell\Modules'),
        (Join-Path -Path $profileDir -ChildPath 'Documents\WindowsPowerShell\Modules')
    )
    foreach ($leaf in @('Documents', 'Desktop', 'Downloads')) {
        Invoke-Walk -Root (Join-Path -Path $profileDir -ChildPath $leaf) -Scope ('Profile\' + $leaf) -SkipPath $moduleDirs
    }
    try {
        foreach ($file in (New-Object -TypeName 'System.IO.DirectoryInfo' -ArgumentList $profileDir).GetFiles()) {
            $fact = Get-FileFact -File $file -Scope 'Profile\Root'
            $rows.Add((ConvertTo-InventoryRow -Scope 'Profile\Root' -Kind 'File' -Path $file.FullName -Name $file.Name -Extension $file.Extension -Bytes $file.Length -FileCount 1 -LastWriteUtc $file.LastWriteTimeUtc -Sha256 $fact.Sha256 -Signature $fact.Signature))
        }
        Add-HealthRow -Query 'List Profile\Root' -Result 'OK' -Detail $profileDir
    }
    catch { Add-HealthRow -Query 'List Profile\Root' -Result 'Failed' -Detail $_.Exception.Message }

    # 2. Per-account PowerShell modules
    foreach ($moduleDir in $moduleDirs) {
        if (-not [System.IO.Directory]::Exists($moduleDir)) { continue }
        try {
            foreach ($module in (New-Object -TypeName 'System.IO.DirectoryInfo' -ArgumentList $moduleDir).GetDirectories()) {
                $versions = @($module.GetDirectories() | Where-Object -FilterScript { $_.Name -match '^\d+(\.\d+){1,3}' })
                if ($versions.Count -eq 0) { $versions = @($module) }
                foreach ($versionDir in $versions) {
                    $total = Get-FolderTotal -Path $versionDir.FullName
                    $label = $(if ($versionDir.FullName -eq $module.FullName) { $module.Name } else { '{0} {1}' -f $module.Name, $versionDir.Name })
                    $rows.Add((ConvertTo-InventoryRow -Scope 'Profile\Modules' -Kind 'Module' -Path $versionDir.FullName -Name $label -Bytes $total.Bytes -FileCount $total.Count -LastWriteUtc $total.LastWriteUtc))
                }
            }
            Add-HealthRow -Query 'List Profile\Modules' -Result 'OK' -Detail $moduleDir
        }
        catch { Add-HealthRow -Query 'List Profile\Modules' -Result 'Failed' -Detail $_.Exception.Message }
    }

    # 3. Command history (count of sensitive lines only; no content returned)
    Invoke-Walk -Root (Join-Path -Path $roamingAppData -ChildPath 'Microsoft\Windows\PowerShell\PSReadLine') -Scope 'Profile\CommandHistory'

    # 4. AppData top-level folders (sizes only for folders of interest)
    foreach ($pair in @(@('Profile\LocalAppData', $localAppData), @('Profile\RoamingAppData', $roamingAppData))) {
        if (-not [System.IO.Directory]::Exists($pair[1])) { Add-HealthRow -Query ('List ' + $pair[0]) -Result 'NotFound' -Detail $pair[1]; continue }
        try {
            foreach ($dir in (New-Object -TypeName 'System.IO.DirectoryInfo' -ArgumentList $pair[1]).GetDirectories()) {
                if ($dir.Name -match $Spec.AppDataSizePattern) {
                    $total = Get-FolderTotal -Path $dir.FullName
                    $rows.Add((ConvertTo-InventoryRow -Scope $pair[0] -Kind 'AppDataFolder' -Path $dir.FullName -Name $dir.Name -Bytes $total.Bytes -FileCount $total.Count -LastWriteUtc $total.LastWriteUtc))
                }
                else {
                    $rows.Add((ConvertTo-InventoryRow -Scope $pair[0] -Kind 'AppDataFolder' -Path $dir.FullName -Name $dir.Name -LastWriteUtc $dir.LastWriteTimeUtc -Note 'Size not measured'))
                }
            }
            Add-HealthRow -Query ('List ' + $pair[0]) -Result 'OK' -Detail $pair[1]
        }
        catch { Add-HealthRow -Query ('List ' + $pair[0]) -Result 'Failed' -Detail $_.Exception.Message }
    }

    # 5. The account's own Edge profile, Temp and Recycle Bin (summaries)
    Add-FolderSummary -Path (Join-Path -Path $localAppData -ChildPath 'Microsoft\Edge\User Data') -Scope 'Profile\EdgeUserData' -Kind 'Folder'
    $tempDir = Join-Path -Path $localAppData -ChildPath 'Temp'
    Add-FolderSummary -Path $tempDir -Scope 'Profile\Temp' -Kind 'Folder'
    if ([System.IO.Directory]::Exists($tempDir)) {
        try {
            foreach ($entry in (New-Object -TypeName 'System.IO.DirectoryInfo' -ArgumentList $tempDir).GetFileSystemInfos()) {
                if ($entry.Name -match $Spec.TempNamePattern) {
                    $isDir = $entry -is [System.IO.DirectoryInfo]
                    $size = $(if ($isDir) { (Get-FolderTotal -Path $entry.FullName).Bytes } else { $entry.Length })
                    $rows.Add((ConvertTo-InventoryRow -Scope 'Profile\Temp' -Kind $(if ($isDir) { 'Folder' } else { 'File' }) -Path $entry.FullName -Name $entry.Name -Extension $(if ($isDir) { '' } else { $entry.Extension }) -Bytes $size -LastWriteUtc $entry.LastWriteTimeUtc))
                }
            }
        }
        catch { Add-HealthRow -Query 'List Profile\Temp' -Result 'Failed' -Detail $_.Exception.Message }
    }
    $fixedDrives = @([System.IO.DriveInfo]::GetDrives() | Where-Object -FilterScript { $_.DriveType -eq [System.IO.DriveType]::Fixed -and $_.IsReady })
    try {
        $sid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        foreach ($drive in $fixedDrives) {
            $binPath = Join-Path -Path $drive.RootDirectory.FullName -ChildPath ('$Recycle.Bin\' + $sid)
            if ([System.IO.Directory]::Exists($binPath)) { Add-FolderSummary -Path $binPath -Scope 'Profile\RecycleBin' -Kind 'RecycleBin' }
        }
    }
    catch { Add-HealthRow -Query 'Summary Profile\RecycleBin' -Result 'Failed' -Detail $_.Exception.Message }

    # 6. Machine: non-standard folders and files at each fixed drive root
    foreach ($drive in $fixedDrives) {
        $rootPath = $drive.RootDirectory.FullName
        try {
            foreach ($entry in $drive.RootDirectory.GetFileSystemInfos()) {
                if ($entry -is [System.IO.DirectoryInfo]) {
                    if ($Spec.BaselineRootNames -contains $entry.Name) { continue }
                    $total = Get-FolderTotal -Path $entry.FullName
                    $rows.Add((ConvertTo-InventoryRow -Scope 'Machine\DriveRoot' -Kind 'MachineFolder' -Path $entry.FullName -Name $entry.Name -Bytes $total.Bytes -FileCount $total.Count -LastWriteUtc $total.LastWriteUtc -Note ('Unreadable subfolders: ' + $total.Errors)))
                    Invoke-Walk -Root $entry.FullName -Scope ('Machine\' + $entry.Name)
                }
                else {
                    $rows.Add((ConvertTo-InventoryRow -Scope 'Machine\DriveRoot' -Kind 'File' -Path $entry.FullName -Name $entry.Name -Extension $entry.Extension -Bytes $entry.Length -FileCount 1 -LastWriteUtc $entry.LastWriteTimeUtc))
                }
            }
            Add-HealthRow -Query 'List Machine\DriveRoot' -Result 'OK' -Detail $rootPath
        }
        catch { Add-HealthRow -Query 'List Machine\DriveRoot' -Result 'Failed' -Detail ('{0}: {1}' -f $rootPath, $_.Exception.Message) }
    }

    # 7. Extra paths
    foreach ($extra in @($Spec.ExtraPaths)) {
        if ([string]::IsNullOrWhiteSpace($extra)) { continue }
        Invoke-Walk -Root $extra -Scope ('Extra\' + (Split-Path -Path $extra -Leaf))
    }

    # 8. Profiles present on the server (names only)
    $usersRoot = Split-Path -Path $profileDir -Parent
    try {
        foreach ($dir in (New-Object -TypeName 'System.IO.DirectoryInfo' -ArgumentList $usersRoot).GetDirectories()) {
            $rows.Add((ConvertTo-InventoryRow -Scope 'Machine\Users' -Kind 'ProfileFolder' -Path $dir.FullName -Name $dir.Name -LastWriteUtc $dir.LastWriteTimeUtc))
        }
        Add-HealthRow -Query 'List Machine\Users' -Result 'OK' -Detail $usersRoot
    }
    catch { Add-HealthRow -Query 'List Machine\Users' -Result 'Failed' -Detail $_.Exception.Message }

    # 9. Client software and machine-wide modules (presence only)
    $programRoots = @($env:ProgramFiles, ${env:ProgramFiles(x86)}, (Join-Path -Path $localAppData -ChildPath 'Programs')) | Where-Object -FilterScript { $_ -and [System.IO.Directory]::Exists($_) }
    foreach ($programRoot in $programRoots) {
        try {
            foreach ($dir in (New-Object -TypeName 'System.IO.DirectoryInfo' -ArgumentList $programRoot).GetDirectories()) {
                if ($dir.Name -match $Spec.AppNamePattern) {
                    $rows.Add((ConvertTo-InventoryRow -Scope 'Machine\Software' -Kind 'InstalledApp' -Path $dir.FullName -Name $dir.Name -LastWriteUtc $dir.LastWriteTimeUtc))
                }
            }
        }
        catch { Add-HealthRow -Query 'List Machine\Software' -Result 'Failed' -Detail ('{0}: {1}' -f $programRoot, $_.Exception.Message) }
    }
    foreach ($leaf in @('PowerShell\Modules', 'WindowsPowerShell\Modules')) {
        if (-not $env:ProgramFiles) { Add-HealthRow -Query 'List Machine\Modules' -Result 'NotFound' -Detail 'ProgramFiles not set'; break }
        $machineModules = Join-Path -Path $env:ProgramFiles -ChildPath $leaf
        if (-not [System.IO.Directory]::Exists($machineModules)) { continue }
        try {
            foreach ($dir in (New-Object -TypeName 'System.IO.DirectoryInfo' -ArgumentList $machineModules).GetDirectories()) {
                if ($dir.Name -match $Spec.ModuleNamePattern) {
                    $rows.Add((ConvertTo-InventoryRow -Scope 'Machine\Software' -Kind 'MachineModule' -Path $dir.FullName -Name $dir.Name -LastWriteUtc $dir.LastWriteTimeUtc))
                }
            }
        }
        catch { Add-HealthRow -Query 'List Machine\Modules' -Result 'Failed' -Detail $_.Exception.Message }
    }

    # 10. Scheduled tasks that point at migration accounts, folders or tools (visible to this account)
    try {
        $taskCount = 0
        foreach ($task in @(Get-ScheduledTask -ErrorAction Stop)) {
            $actionText = @(foreach ($action in @($task.Actions)) {
                    $exe = $action.PSObject.Properties['Execute']
                    $arg = $action.PSObject.Properties['Arguments']
                    ('{0} {1}' -f $(if ($exe) { $exe.Value } else { '' }), $(if ($arg) { $arg.Value } else { '' })).Trim()
                }) -join '; '
            $userId = ''
            $principalProperty = $task.PSObject.Properties['Principal']
            if ($principalProperty -and $principalProperty.Value) {
                $userProperty = $principalProperty.Value.PSObject.Properties['UserId']
                if ($userProperty) { $userId = [string]$userProperty.Value }
            }
            if (($actionText -match $Spec.TaskPattern) -or ($userId -match $Spec.TaskPattern)) {
                $taskCount++
                $rows.Add((ConvertTo-InventoryRow -Scope 'Machine\ScheduledTasks' -Kind 'ScheduledTask' -Path ($task.TaskPath + $task.TaskName) -Name $task.TaskName -Note ('Runs as ' + $userId)))
            }
        }
        Add-HealthRow -Query 'List Machine\ScheduledTasks' -Result 'OK' -Detail ('{0} matching tasks visible to this account' -f $taskCount)
    }
    catch { Add-HealthRow -Query 'List Machine\ScheduledTasks' -Result 'Failed' -Detail $_.Exception.Message }

    # 11. Stored Windows credentials (target names only; no secrets are readable)
    try {
        # Native command: stdout only; stderr is discarded and the exit code decides (5.1 raises stderr lines as errors under Stop)
        $previousPreference = $ErrorActionPreference
        $ErrorActionPreference = 'Continue'
        try { $output = @(& cmdkey.exe /list 2>$null); $exitCode = $LASTEXITCODE }
        finally { $ErrorActionPreference = $previousPreference }
        if ($exitCode -ne 0) { Add-HealthRow -Query 'List Profile\StoredCredentials' -Result 'Failed' -Detail ('cmdkey exit code ' + $exitCode) }
        else {
            $targets = @($output | ForEach-Object -Process { [string]$_ } | Where-Object -FilterScript { $_ -match '^\s*Target:\s*(.+)$' } | ForEach-Object -Process { ($_ -replace '^\s*Target:\s*', '').Trim() })
            foreach ($target in $targets) {
                $rows.Add((ConvertTo-InventoryRow -Scope 'Profile\StoredCredentials' -Kind 'StoredCredential' -Path $target -Name $target))
            }
            Add-HealthRow -Query 'List Profile\StoredCredentials' -Result 'OK' -Detail ('{0} entries; a remote session may not show every entry' -f $targets.Count)
        }
    }
    catch { Add-HealthRow -Query 'List Profile\StoredCredentials' -Result 'Failed' -Detail $_.Exception.Message }

    [pscustomobject]@{ Context = $context; Rows = $rows.ToArray(); Health = $health.ToArray() }
}
#endregion Scan block

#region Local helpers
function Write-Status {
    <#
    .SYNOPSIS
        Writes an operator status line to the information stream (shown by default).
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)] [AllowEmptyString()] [string]$Message)
    Write-Information -MessageData $Message -InformationAction Continue
}

function Get-PTCCCleanupCategory {
    <#
    .SYNOPSIS
        Classifies one inventory row into a category and a proposed clean-up action.
    .DESCRIPTION
        Rules are checked in order; the first match wins. Actions: HandOver, Remove, RemoveLast, Review, Report.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory)] [object]$Row,
        [Parameter(Mandatory)] [string]$RowOwner,
        [Parameter(Mandatory)] [string]$PrimaryOwner,
        [Parameter(Mandatory)] [string]$OurScriptPattern
    )
    $path = [string]$Row.Path
    $name = [string]$Row.Name
    $kind = [string]$Row.Kind
    $scope = [string]$Row.Scope
    $ext = ([string]$Row.Extension).ToLowerInvariant()
    $sig = [string]$Row.Signature
    $inTest = $path -match '\\Test\\'

    $result = {
        param($Category, $Action, $Note)
        [pscustomobject]@{ Category = $Category; ProposedAction = $Action; RuleNote = $Note }
    }

    if ($kind -eq 'ProfileFolder') { return & $result 'UserProfile' 'Report' 'Profile listing only; local profiles go when the client deletes the accounts' }
    if ($kind -in @('InstalledApp', 'MachineModule')) { return & $result 'ClientSoftware' 'Report' 'Software on the server; not part of this clean-up' }
    if ($kind -eq 'ScheduledTask') { return & $result 'ScheduledTask' 'Review' 'Check who created it' }
    if ($kind -eq 'StoredCredential') { return & $result 'StoredCredential' 'Review' 'Stored Windows credential (name only)' }
    if ($sig -eq 'PSCredential' -or $path -match '\\(ServiceAccountCredentials|ShareGateCredentials)(\\|$)') {
        $action = $(if ($path -match '\\ServiceAccountCredentials(\\|$)') { 'RemoveLast' } else { 'Remove' })
        return & $result 'StoredPassword' $action 'Encrypted account password; never handed over'
    }
    if ($path -match '\\EdgeProfile(\\|$)') { return & $result 'BrowserProfile' 'Remove' 'Browser profile made by the screenshot runs; holds sign-in data' }
    if ($scope -like 'Machine\*' -or $scope -like 'Extra\*') {
        if ($path -match 'LinkFixing') { return & $result 'LinkFixing' 'Review' 'LinkFixing tool or its output; decide with the LinkFixing team' }
        if ($sig -like 'Content:*') { return & $result 'MachineFile' 'Review' 'Mentions ProteconCorp, LLC markers' }
        if ([string]$Row.Extension -in @('.ps1', '.psm1', '.psd1')) { return & $result 'MachineFile' 'Review' 'Script outside the profiles' }
        return & $result 'MachineFile' 'Report' 'Outside the profile'
    }
    if ($scope -eq 'Profile\EdgeUserData') { return & $result 'BrowserProfile' 'Review' "The account's own Edge profile" }
    if ($scope -eq 'Profile\CommandHistory') { return & $result 'CommandHistory' 'Remove' 'PowerShell command history' }
    if ($kind -eq 'Module') { return & $result 'AccountModule' 'Review' 'PowerShell module installed for this account' }
    if ($path -match '\\ServerCleanup(\\|$)') { return & $result 'CleanupTool' 'RemoveLast' 'Output of this clean-up' }
    if ($path -match '\\Documents\\Migration\\Status\\') { return & $result 'CollectedCopy' 'Remove' 'Copies collected from the other servers; originals are listed on their own server' }
    if (-not $inTest) {
        if ($path -match '\\Approvals\\') { return & $result 'Evidence' 'HandOver' 'Approval record' }
        if ($name -match '_Ledger\.csv$') { return & $result 'Evidence' 'HandOver' 'Ledger' }
        if ($path -match '\\Runs\\[^\\]+\\[^\\]+\.(csv|json)$' -and $path -match '\\(NestedCopyRemoval|PublishingFeature)\\') { return & $result 'Evidence' 'HandOver' 'Approved-change run result' }
        if ($name -match '-(Results|ShareGateReport)-.+\.(csv|xlsx)$') { return & $result 'Evidence' 'HandOver' 'Run result or ShareGate report' }
        if ($name -match '^HubServiceAccountAdmins_.+\.csv$') { return & $result 'Evidence' 'HandOver' 'Service accounts added as site admins' }
    }
    if ($ext -in @('.ps1', '.psm1', '.psd1')) {
        if ($RowOwner -eq $PrimaryOwner -or $name -match $OurScriptPattern) { return & $result 'Script' 'Remove' 'ProteconCorp, LLC script or profile' }
        return & $result 'ScriptOther' 'Review' 'Script not recognised as ours'
    }
    if ($ext -eq '.log' -or $name -match 'transcript' -or $path -match '\\Logs\\') { return & $result 'TranscriptLog' 'Remove' 'Transcript or log' }
    if ($name -match '\.(previous|lock|bak)$' -or $name -match 'checkpoint' -or $path -match '\\(Checkpoints|State)\\') { return & $result 'RunState' 'Remove' 'Checkpoint or run state' }
    if ($ext -eq '.msi') { return & $result 'Installer' 'Review' 'Installer downloaded for the server' }
    if ($ext -eq '.zip') { return & $result 'Archive' 'Remove' 'Package; its files are listed separately where they still exist' }
    if ($kind -eq 'RecycleBin') { return & $result 'RecycleBin' 'Remove' 'Emptied at the end' }
    if ($scope -eq 'Profile\Temp') { return & $result 'Temp' 'Review' 'Temp folder of the account' }
    if ($kind -eq 'AppDataFolder') {
        if ($name -match 'ShareGate|LinkFixing|PnP') { return & $result 'AppData' 'Review' 'Tool data in AppData' }
        return & $result 'AppData' 'Report' 'AppData folder'
    }
    if ($path -match '\\Documents\\Migration\\') { return & $result 'RunInput' 'Remove' 'Input, working file or output of a run' }
    if ($scope -in @('Profile\Downloads', 'Profile\Desktop', 'Profile\Root')) { return & $result 'Download' 'Review' 'Downloaded or desktop file' }
    return & $result 'Unclassified' 'Review' 'No rule matched'
}

function Get-PTCCByteTotal {
    <#
    .SYNOPSIS
        Sums the Bytes of rows, ignoring unmeasured (-1) values; 0 for no rows.
    #>
    [CmdletBinding()]
    [OutputType([long])]
    param([AllowEmptyCollection()] [object[]]$Rows = @())
    $total = [long]0
    foreach ($row in $Rows) { $bytes = [long]$row.Bytes; if ($bytes -gt 0) { $total += $bytes } }
    return $total
}

function Export-PTCCCsvAtomic {
    <#
    .SYNOPSIS
        Writes rows to CSV through a temporary file in the same folder, then replaces the target.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)] [AllowEmptyCollection()] [object[]]$InputObject, [Parameter(Mandatory)] [string]$Path, [string[]]$Header)
    $temp = $Path + '.tmp'
    if ($InputObject.Count -eq 0) {
        $line = ($Header | ForEach-Object -Process { '"{0}"' -f $_ }) -join ','
        Set-Content -LiteralPath $temp -Value $line -Encoding utf8
    }
    else { $InputObject | Export-Csv -LiteralPath $temp -Encoding utf8 }
    Move-Item -LiteralPath $temp -Destination $Path -Force
}

function Write-PTCCTextAtomic {
    <#
    .SYNOPSIS
        Writes text through a temporary file in the same folder, then replaces the target.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)] [string]$Path, [Parameter(Mandatory)] [string]$Value)
    $temp = $Path + '.tmp'
    Set-Content -LiteralPath $temp -Value $Value -Encoding utf8
    Move-Item -LiteralPath $temp -Destination $Path -Force
}
#endregion Local helpers

#region Main
try {
    if (-not $ProfilePath) { throw 'Pass -ProfilePath (the client profile, ClientProfile.psd1).' }
    $clientProfile = Import-PTCCClientProfile -Path $ProfilePath
    $accountRows = @(Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Servers.Accounts' -Required)
    $logonDomain = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Cleanup.LogonDomain' -Pattern '^[A-Za-z0-9-]{1,15}$' -Required
    $primaryOwner = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Cleanup.PrimaryOwner' -Required
    $ourScriptPattern = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Cleanup.OurScriptPattern' -Required
    if (-not $OutputRoot) { $OutputRoot = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Cleanup.OutputRoot' -ParameterName 'OutputRoot' -Required }
    if (-not $AccountCacheFolder) { $AccountCacheFolder = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Cleanup.CredentialCache' -ParameterName 'AccountCacheFolder' -Required }
    $profileExtra = @(Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Cleanup.ExtraPaths' -Default @())
    $contentPatterns = @(Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Cleanup.ContentPatterns' -Required)
    $taskPattern = Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Cleanup.TaskPattern' -Required
    $null = [regex]::new($ourScriptPattern)
    $null = [regex]::new($taskPattern)

    $targets = @(foreach ($entry in $accountRows) {
            if ($entry -isnot [System.Collections.IDictionary]) { throw 'Servers.Accounts entries must be @{ Account = ...; Server = ...; Owner = ... }.' }
            foreach ($key in @('Account', 'Server', 'Owner')) { if (-not $entry.Contains($key) -or [string]::IsNullOrWhiteSpace([string]$entry[$key])) { throw "A Servers.Accounts entry has no $key." } }
            if ([string]$entry.Account -notmatch '^[A-Za-z0-9_.-]{1,20}$') { throw "Servers.Accounts: account name '$($entry.Account)' is not a plain Windows account name." }
            if ([string]$entry.Server -notmatch '^[A-Za-z0-9.-]{1,253}$') { throw "Servers.Accounts: server name '$($entry.Server)' is not a host name." }
            [pscustomobject]@{ Account = [string]$entry.Account; Server = [string]$entry.Server; Owner = [string]$entry.Owner }
        })
    $knownOwners = @($targets.Owner | Sort-Object -Unique)
    if (-not $Owner) { $Owner = $knownOwners }
    foreach ($name in $Owner) { if ($knownOwners -notcontains $name) { throw ("Unknown owner '{0}'. Owners in the profile: {1}." -f $name, ($knownOwners -join ', ')) } }
    if ($Server) {
        $knownServers = @($targets.Server | Sort-Object -Unique)
        foreach ($name in $Server) { if ($knownServers -notcontains $name) { throw ("Unknown server '{0}'. Servers in the profile: {1}." -f $name, ($knownServers -join ', ')) } }
    }
    $targets = @($targets | Where-Object -FilterScript { $Owner -contains $_.Owner -and (-not $Server -or $Server -contains $_.Server) } | Sort-Object -Property Server, Account)
    if ($targets.Count -eq 0) { throw 'No accounts match -Owner and -Server.' }
    $duplicates = @($targets | Group-Object -Property Server, Account | Where-Object -FilterScript { $_.Count -gt 1 })
    if ($duplicates.Count -gt 0) { throw 'Servers.Accounts lists the same account on the same server more than once.' }
}
catch {
    Write-Error -Message ('Input problem: {0}' -f $_.Exception.Message) -ErrorAction Continue
    exit 2
}

$runId = (Get-Date).ToString('yyyyMMdd-HHmmss')
$OutputRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputRoot)
$AccountCacheFolder = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($AccountCacheFolder)
$runFolder = Join-Path -Path $OutputRoot -ChildPath ('Inventory\' + $runId)
$thisComputer = $env:COMPUTERNAME
$thisUser = $env:USERNAME

Write-Status -Message ('=== {0} {1} | read-only | {2}\{3} | PowerShell {4} {5} ===' -f $script:ScriptName, $script:ScriptVersion, $thisComputer, $thisUser, $PSVersionTable.PSEdition, $PSVersionTable.PSVersion)
Write-Status -Message ('Client {0} | profile {1} | owners {2} | {3} account(s) on {4} server(s)' -f $clientProfile.ClientName, $clientProfile.ProfilePath, ($Owner -join ', '), $targets.Count, @($targets.Server | Sort-Object -Unique).Count)
Write-Status -Message ('Output (local only, holds paths and account names): {0}' -f $runFolder)
Write-Status -Message 'Nothing is changed on any server.'

# Credentials first, so the scan runs unattended afterwards
$credentials = @{}
$skipped = New-Object -TypeName 'System.Collections.Generic.List[object]'
foreach ($target in $targets) {
    $key = '{0}|{1}' -f $target.Server, $target.Account
    $shortServer = ($target.Server -split '\.')[0]
    if ($shortServer -ieq $thisComputer -and $target.Account -ieq $thisUser) { $credentials[$key] = 'Local'; continue }
    $qualified = '{0}\{1}' -f $logonDomain, $target.Account
    $cacheFile = Join-Path -Path $AccountCacheFolder -ChildPath (($qualified -replace '[\\/:*?"<>|@]', '_') + '.xml')
    $credential = $null
    if (Test-Path -LiteralPath $cacheFile -PathType Leaf) {
        try {
            $credential = Import-Clixml -LiteralPath $cacheFile
            if ($credential -isnot [pscredential]) { $credential = $null; Write-Warning -Message ('{0}: stored file is not a credential; asking instead.' -f $qualified) }
        }
        catch { $credential = $null; Write-Warning -Message ('{0}: stored password cannot be read by this account; asking instead.' -f $qualified) }
    }
    if ($null -eq $credential) {
        Write-Status -Message ('{0} on {1}: no stored password. Enter it now (used for this run only, not saved).' -f $qualified, $target.Server)
        try { $credential = Get-Credential -UserName $qualified -Message ('Password for {0} (inventory of {1}; not saved)' -f $qualified, $target.Server) }
        catch { $credential = $null; Write-Warning -Message ('{0}: password prompt failed: {1}' -f $qualified, $_.Exception.Message) }
    }
    if ($null -eq $credential) { $skipped.Add($target); Write-Warning -Message ('{0} on {1}: no password given; skipped.' -f $qualified, $target.Server); continue }
    $credentials[$key] = $credential
}

$spec = @{
    MaxFilesPerRoot    = $MaxFilesPerRoot
    HashExtensions     = @('.ps1', '.psm1', '.psd1')
    HashPathPattern    = '\\Approvals\\|_Ledger\.csv$|\\Runs\\[^\\]+\\[^\\]+\.(csv|json)$|-(Results|ShareGateReport)-|HubServiceAccountAdmins_'
    HashMaxBytes       = [long]209715200
    CollapseDirNames   = @('EdgeProfile', 'node_modules', '.git')
    HistoryPattern     = '(?i)ApprovalCode|-(PUB|DEL)-[0-9A-F]{4}-|ConvertTo-SecureString|-Password\b|Get-Credential|Import-Clixml'
    ContentScan        = (-not $SkipContentScan)
    ContentPatterns    = $contentPatterns
    TextExtensions     = @('.ps1', '.psm1', '.psd1', '.csv', '.txt', '.log', '.json', '.xml', '.md', '.config', '.ini', '.html')
    ContentMaxBytes    = [long]5242880
    ContentBudgetBytes = [long]314572800
    AppDataSizePattern = '(?i)ShareGate|LinkFixing|PnP|PowerShell'
    TempNamePattern    = '(?i)ShareGate|PnP|PTCC|Migration|Protecon'
    BaselineRootNames  = @('$Recycle.Bin', '$WinREAgent', '$SysReset', '$Windows.~BT', '$Windows.~WS', 'Boot', 'Config.Msi', 'Documents and Settings', 'inetpub', 'PerfLogs', 'Program Files', 'Program Files (x86)', 'ProgramData', 'Recovery', 'System Volume Information', 'Users', 'Windows', 'WindowsAzure', 'Packages')
    AppNamePattern     = '(?i)ShareGate|^PowerShell$'
    ModuleNamePattern  = '(?i)^(PnP|ShareGate|Sharegate|Pester|PSScriptAnalyzer|ImportExcel|Microsoft\.Online\.SharePoint)'
    TaskPattern        = $taskPattern
    ExtraPaths         = @(@($profileExtra) + @($ExtraPath) | Where-Object -FilterScript { $_ } | Sort-Object -Unique)
}

$inventory = New-Object -TypeName 'System.Collections.Generic.List[object]'
$queryHealth = New-Object -TypeName 'System.Collections.Generic.List[object]'
$machineSeen = New-Object -TypeName 'System.Collections.Generic.HashSet[string]' -ArgumentList ([System.StringComparer]::OrdinalIgnoreCase)
$targetResults = New-Object -TypeName 'System.Collections.Generic.List[object]'
foreach ($target in $skipped) { $targetResults.Add([pscustomobject]@{ Server = $target.Server; Account = $target.Account; Owner = $target.Owner; Result = 'Skipped'; Detail = 'No password given'; Rows = 0 }) }

$index = 0
foreach ($target in $targets) {
    $key = '{0}|{1}' -f $target.Server, $target.Account
    if (-not $credentials.ContainsKey($key)) { continue }
    $index++
    Write-Progress -Activity 'Server clean-up inventory (read-only)' -Status ('{0} on {1} ({2} of {3})' -f $target.Account, $target.Server, $index, $credentials.Count) -PercentComplete ([int](100 * ($index - 1) / [math]::Max(1, $credentials.Count)))
    Write-Status -Message ('[{0}/{1}] {2} on {3}: reading...' -f $index, $credentials.Count, $target.Account, $target.Server)
    $started = Get-Date
    try {
        if ($credentials[$key] -is [string]) { $result = & $script:ScanBlock $spec }
        else { $result = Invoke-Command -ComputerName $target.Server -Credential $credentials[$key] -Authentication Negotiate -ScriptBlock $script:ScanBlock -ArgumentList $spec -ErrorAction Stop }
        $context = $result.Context
        $shortServer = ($target.Server -split '\.')[0]
        if ([string]$context.Computer -ine $shortServer -or [string]$context.UserName -ine $target.Account) {
            throw ('identity check failed: expected {0} on {1}, got {2} on {3}; rows discarded' -f $target.Account, $shortServer, $context.User, $context.Computer)
        }
        $machineScopes = @('Machine\', 'Extra\')
        $added = 0; $duplicateMachineRows = 0
        foreach ($row in @($result.Rows)) {
            $isMachine = @($machineScopes | Where-Object -FilterScript { ([string]$row.Scope).StartsWith($_) }).Count -gt 0
            if ($isMachine) {
                if (-not $machineSeen.Add(('{0}|{1}|{2}' -f $target.Server, $row.Kind, $row.Path))) { $duplicateMachineRows++; continue }
            }
            $rowOwner = $(if ($isMachine) { 'Machine' } else { $target.Owner })
            $class = Get-PTCCCleanupCategory -Row $row -RowOwner $rowOwner -PrimaryOwner $primaryOwner -OurScriptPattern $ourScriptPattern
            $confirm = $(if (-not $isMachine -and $target.Owner -ne $primaryOwner -and $class.ProposedAction -in @('Remove', 'RemoveLast', 'HandOver')) { $target.Owner } else { '' })
            $inventory.Add([pscustomobject]@{
                    Server = $target.Server; Account = $target.Account; Owner = $rowOwner
                    Category = $class.Category; ProposedAction = $class.ProposedAction; ConfirmBy = $confirm
                    Scope = $row.Scope; Kind = $row.Kind; Path = $row.Path; Name = $row.Name; Extension = $row.Extension
                    Bytes = $row.Bytes; FileCount = $row.FileCount; LastWriteUtc = $row.LastWriteUtc
                    Sha256 = $row.Sha256; Signature = $row.Signature; RuleNote = $class.RuleNote; Note = $row.Note
                })
            $added++
        }
        foreach ($item in @($result.Health)) {
            $queryHealth.Add([pscustomobject]@{ Server = $target.Server; Account = $target.Account; Query = $item.Query; Result = $item.Result; Detail = $item.Detail })
        }
        $problems = @(@($result.Health) | Where-Object -FilterScript { $_.Result -in @('Failed', 'Truncated') }).Count
        $targetResults.Add([pscustomobject]@{ Server = $target.Server; Account = $target.Account; Owner = $target.Owner; Result = $(if ($problems -gt 0) { 'ReadWithGaps' } else { 'Read' }); Detail = ('{0} rows; {1} machine rows already listed by another account; {2} failed or truncated queries; {3} {4}; {5:n0} s' -f $added, $duplicateMachineRows, $problems, $context.PSEdition, $context.PSVersion, ((Get-Date) - $started).TotalSeconds); Rows = $added })
        Write-Status -Message ('    {0} rows ({1} failed or truncated queries)' -f $added, $problems)
    }
    catch {
        $message = $_.Exception.Message
        $targetResults.Add([pscustomobject]@{ Server = $target.Server; Account = $target.Account; Owner = $target.Owner; Result = 'Failed'; Detail = $message; Rows = 0 })
        $queryHealth.Add([pscustomobject]@{ Server = $target.Server; Account = $target.Account; Query = 'Target'; Result = 'Failed'; Detail = $message })
        Write-Warning -Message ('{0} on {1}: {2}' -f $target.Account, $target.Server, $message)
    }
}
Write-Progress -Activity 'Server clean-up inventory (read-only)' -Completed

# Outputs (local only)
$null = New-Item -ItemType Directory -Path $runFolder -Force
$inventoryHeader = @('Server', 'Account', 'Owner', 'Category', 'ProposedAction', 'ConfirmBy', 'Scope', 'Kind', 'Path', 'Name', 'Extension', 'Bytes', 'FileCount', 'LastWriteUtc', 'Sha256', 'Signature', 'RuleNote', 'Note')
$inventoryRows = @($inventory.ToArray() | Sort-Object -Property Server, Account, ProposedAction, Category, Path)
$inventoryPath = Join-Path -Path $runFolder -ChildPath 'Inventory.csv'
Export-PTCCCsvAtomic -InputObject $inventoryRows -Path $inventoryPath -Header $inventoryHeader

$summaryRows = @($inventoryRows | Group-Object -Property Server, Account, Owner, ProposedAction, Category | ForEach-Object -Process {
        $first = $_.Group[0]
        $bytes = Get-PTCCByteTotal -Rows @($_.Group)
        [pscustomobject]@{ Server = $first.Server; Account = $first.Account; Owner = $first.Owner; ProposedAction = $first.ProposedAction; Category = $first.Category; Rows = $_.Count; MB = [math]::Round($bytes / 1MB, 1) }
    })
Export-PTCCCsvAtomic -InputObject $summaryRows -Path (Join-Path -Path $runFolder -ChildPath 'Summary.csv') -Header @('Server', 'Account', 'Owner', 'ProposedAction', 'Category', 'Rows', 'MB')
$handOverRows = @($inventoryRows | Where-Object -FilterScript { $_.ProposedAction -eq 'HandOver' })
Export-PTCCCsvAtomic -InputObject $handOverRows -Path (Join-Path -Path $runFolder -ChildPath 'HandOverCandidates.csv') -Header $inventoryHeader
Export-PTCCCsvAtomic -InputObject @($queryHealth.ToArray()) -Path (Join-Path -Path $runFolder -ChildPath 'QueryHealth.csv') -Header @('Server', 'Account', 'Query', 'Result', 'Detail')
Export-PTCCCsvAtomic -InputObject @($targetResults.ToArray()) -Path (Join-Path -Path $runFolder -ChildPath 'Targets.csv') -Header @('Server', 'Account', 'Owner', 'Result', 'Detail', 'Rows')

$inventoryHash = (Get-FileHash -LiteralPath $inventoryPath -Algorithm SHA256).Hash
$failedTargets = @($targetResults | Where-Object -FilterScript { $_.Result -ne 'Read' })
$runInfo = [ordered]@{
    Script          = $script:ScriptName
    ScriptVersion   = $script:ScriptVersion
    RunId           = $runId
    RunOn           = ('{0}\{1}' -f $thisComputer, $thisUser)
    TimeZone        = [System.TimeZoneInfo]::Local.Id
    FinishedUtc     = [datetime]::UtcNow.ToString('o')
    ProfilePath     = $clientProfile.ProfilePath
    ProfileVersion  = [string]$clientProfile['ProfileVersion']
    Owners          = @($Owner)
    Servers         = @($targets.Server | Sort-Object -Unique)
    ExtraPaths      = @($spec.ExtraPaths)
    ContentScan     = [bool]$spec.ContentScan
    Targets         = [ordered]@{ Selected = $targets.Count; Read = @($targetResults | Where-Object -FilterScript { $_.Result -eq 'Read' }).Count; ReadWithGaps = @($targetResults | Where-Object -FilterScript { $_.Result -eq 'ReadWithGaps' }).Count; Failed = @($targetResults | Where-Object -FilterScript { $_.Result -eq 'Failed' }).Count; Skipped = $skipped.Count }
    Rows            = $inventoryRows.Count
    InventorySha256 = $inventoryHash
    Note            = 'Read-only inventory. Local-only file: holds paths and account names; never send to the client.'
}
Write-PTCCTextAtomic -Path (Join-Path -Path $runFolder -ChildPath 'RunInfo.json') -Value ($runInfo | ConvertTo-Json -Depth 5)

Write-Status -Message ''
Write-Status -Message '=== Summary (read-only; nothing changed) ==='
foreach ($group in @($inventoryRows | Group-Object -Property ProposedAction | Sort-Object -Property Name)) {
    $bytes = Get-PTCCByteTotal -Rows @($group.Group)
    Write-Status -Message ('{0,-11} {1,8} rows {2,10:n1} MB' -f $group.Name, $group.Count, ($bytes / 1MB))
}
foreach ($item in $targetResults) { if ($item.Result -ne 'Read') { Write-Warning -Message ('{0} on {1}: {2} - {3}' -f $item.Account, $item.Server, $item.Result, $item.Detail) } }
Write-Status -Message ('Targets read {0} (with gaps {1}), failed {2}, skipped {3}, of {4}; inventory rows {5}; Inventory.csv SHA-256 {6}' -f $runInfo.Targets.Read, $runInfo.Targets.ReadWithGaps, $runInfo.Targets.Failed, $runInfo.Targets.Skipped, $targets.Count, $inventoryRows.Count, $inventoryHash)
Write-Status -Message ('Files: {0}' -f $runFolder)

if ($failedTargets.Count -gt 0) { exit 3 }
exit 0
#endregion Main

# End of Script
