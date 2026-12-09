<#
.SYNOPSIS
    Read-only inventory of ShareGate Migrate installations across migration servers.

.DESCRIPTION
    Connects from one management/migration server to each target server (for
    example the SERVER01-SERVER10 ShareGate hosts) and reports, without changing
    anything:

      - DNS resolution and label-to-hostname mismatches;
      - WinRM availability and the execution identity / elevation on the target;
      - ShareGate products registered machine-wide (HKLM uninstall keys);
      - ShareGate products registered per-user (loaded HKEY_USERS hives);
      - ShareGate.exe binaries under Program Files and user profiles, with versions;
      - which user profiles hold ShareGate app data (AppData\Local\Sharegate);
      - running ShareGate processes and PowerShell hosts with a ShareGate
        module loaded (an active scripted migration).

    Each server is classified by install scope (MachineScope, PerUserScope,
    MixedScope, NotDetected, UnknownNeedsVerification) and whether ShareGate is
    currently in use. The result determines whether a remote silent MSI upgrade
    is feasible and which install scope the upgrade must use.

    This script makes no changes. It is the prerequisite inventory for a
    separate upgrade script.

    The remote inventory block runs in the target's default remoting endpoint,
    which is normally Windows PowerShell 5.1, so that block is written to be
    5.1-compatible. The calling script itself requires PowerShell 7.

.PARAMETER ComputerName
    One or more target server names or FQDNs. Accepts pipeline input.

.PARAMETER InputPath
    Path to a .txt file (one name per line) or a .csv file with a column named
    ComputerName.

.PARAMETER Credential
    Optional fallback credential for WinRM sessions, used for any remote
    target that has no entry in -AccountMapPath. When omitted, the current
    identity is used.

.PARAMETER AccountMapPath
    Optional CSV mapping each server to its own stored credential file.
    Required columns: ComputerName, CredentialPath. CredentialPath may be
    absolute or relative to the CSV's folder, and may be blank for the local
    server. Files must be Export-Clixml PSCredential files that the current
    user can decrypt on this machine (DPAPI). Every file is decrypted and
    validated before any server is contacted. Servers are matched by short
    name, so FQDNs and short names both work. The same CSV can be passed to
    -InputPath because it contains a ComputerName column.

.PARAMETER Authentication
    WinRM authentication mechanism: Kerberos (default) or Negotiate.
    Kerberos is preferred in a domain because it fails with the real cause
    (for example Access is denied) instead of falling back to NTLM and
    reporting a misleading TrustedHosts error.

.PARAMETER OutputDirectory
    Folder for the log and CSV reports. Defaults to .\Logs next to the script.

.PARAMETER ReportTimeZone
    Windows time zone ID used, in addition to the server's local time and
    UTC, for the run start/finish timestamps. Default 'Eastern Standard
    Time' (follows EST/EDT automatically). If the ID is not found, local
    time and UTC are still recorded.

.PARAMETER Version
    Prints the script version and exits. Alias: -v

.EXAMPLE
    .\Get-ShareGateFleetInventory.ps1 -ComputerName (5..14 | ForEach-Object { "GATE$_" })

    Inventories SERVER01 through SERVER10 using the current identity.

.EXAMPLE
    .\Get-ShareGateFleetInventory.ps1 -InputPath .\GateServers.txt -Credential (Import-Clixml -LiteralPath $CredPath)

    Inventories the servers listed in a text file with a stored credential.

.EXAMPLE
    $Map = "$HOME\Documents\Migration\ServiceAccountCredentials\GateCredentialMap.csv"
    .\Get-ShareGateFleetInventory.ps1 -InputPath $Map -AccountMapPath $Map

    Inventories every server listed in the map, connecting to each remote
    server with its own stored service-account credential over Kerberos.

.EXAMPLE
    .\Get-ShareGateFleetInventory.ps1 -v

    Prints the script version and exits.

.NOTES
    Version : 1.2.3
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written authorization from ProteconCorp, LLC.
    Updated : 2026-12-08
    Changes :
      - 1.2.3 - Client-neutral help: example server names replaced with
                SERVER01..SERVER10; full attribution block. No code change.
                Earlier history with the real server names is kept in the
                client project folder.
      - 1.2.2 - Removed Export-Csv -NoTypeInformation (obsolete in
                PowerShell 7.7, printed two warnings per run; no output
                change). #Requires moved below the help block so Get-Help
                finds the help.
      - 1.2.1 - The server's local zone in the Started/Finished lines now
                shows its current name (for example Central Daylight Time
                while daylight saving applies) instead of the Windows zone
                ID, which always reads "Standard".
      - 1.2.0 - Run timing as proof of execution: every log line carries
                the UTC offset; start and finish are logged in server local
                time, UTC and -ReportTimeZone (default Eastern); elapsed
                time is logged even when the run fails; each summary row has
                a CheckedAt ISO 8601 timestamp.
      - 1.1.0 - Added -AccountMapPath (per-server stored credentials,
                validated before any connection) and -Authentication
                (default Kerberos instead of Negotiate). Added
                CredentialSource/CredentialUser columns. Versions are
                normalized to four parts (26.10.3 = 26.10.3.0); raw value
                kept in the installs CSV.
      - 1.0.0 - Initial read-only ShareGate fleet inventory (scope, version,
                in-use detection, DNS/WinRM preflight, CSV reports).
    Shell   : PowerShell 7.x (caller); remote block is Windows PowerShell 5.1 compatible.
    Notes   : Read-only. No #Requires -RunAsAdministrator because work runs
              remotely; the target-side elevation state is reported per server.
              If the file is blocked after download/sync, run Unblock-File on it.
#>
#Requires -Version 7.0
[CmdletBinding(DefaultParameterSetName = 'ByName')]
param(
    [Parameter(Mandatory, ParameterSetName = 'ByName', ValueFromPipeline)]
    [ValidateNotNullOrEmpty()]
    [string[]]$ComputerName,

    [Parameter(Mandatory, ParameterSetName = 'ByFile')]
    [ValidateNotNullOrEmpty()]
    [string]$InputPath,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [System.Management.Automation.PSCredential]$Credential,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateNotNullOrEmpty()]
    [string]$AccountMapPath,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateSet('Kerberos', 'Negotiate')]
    [string]$Authentication = 'Kerberos',

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateNotNullOrEmpty()]
    [string]$OutputDirectory = (Join-Path -Path $PSScriptRoot -ChildPath 'Logs'),

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateNotNullOrEmpty()]
    [string]$ReportTimeZone = 'Eastern Standard Time',

    [Parameter(Mandatory, ParameterSetName = 'VersionOnly')]
    [Alias('v')]
    [switch]$Version
)

begin {
    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Stop'

    $ScriptVersion = '1.2.3'
    $ScriptName = 'Get-ShareGateFleetInventory'

    if ($Version.IsPresent) {
        Write-Output "$ScriptName v$ScriptVersion"
        return
    }

    $TargetNames = [System.Collections.Generic.List[string]]::new()
    $script:LogPath = $null

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------
    function Write-ScriptLog {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory)]
            [string]$Message,

            [ValidateSet('INFO', 'WARN', 'ERROR', 'SUCCESS')]
            [string]$Level = 'INFO'
        )

        $Timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss zzz'
        $Line = '{0} [{1}] {2}' -f $Timestamp, $Level, $Message

        if ($script:LogPath) {
            Add-Content -LiteralPath $script:LogPath -Value $Line -Encoding UTF8
        }

        switch ($Level) {
            'WARN'  { Write-Warning -Message $Message }
            'ERROR' { Write-Warning -Message "ERROR: $Message" }
            default { Write-Information -MessageData $Line -InformationAction Continue }
        }
    }

    function Get-RunClockText {
        [CmdletBinding()]
        [OutputType([string])]
        param(
            [Parameter(Mandatory)]
            [datetime]$Moment,

            [AllowNull()]
            [System.TimeZoneInfo]$ReportZone
        )

        $Parts = [System.Collections.Generic.List[string]]::new()
        $LocalZone = [System.TimeZoneInfo]::Local
        $LocalLabel = if ($LocalZone.IsDaylightSavingTime($Moment)) { $LocalZone.DaylightName } else { $LocalZone.StandardName }
        $Parts.Add(('{0} ({1})' -f $Moment.ToString('yyyy-MM-dd HH:mm:ss zzz'), $LocalLabel))
        $Parts.Add(('UTC {0}Z' -f $Moment.ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss')))

        if ($null -ne $ReportZone) {
            $ReportMoment = [System.TimeZoneInfo]::ConvertTime($Moment, $ReportZone)
            $ZoneLabel = if ($ReportZone.IsDaylightSavingTime($ReportMoment)) { $ReportZone.DaylightName } else { $ReportZone.StandardName }
            $Parts.Add(('{0} {1}' -f $ReportMoment.ToString('yyyy-MM-dd HH:mm:ss'), $ZoneLabel))
        }

        return ($Parts -join ' | ')
    }

    function Format-Elapsed {
        [CmdletBinding()]
        [OutputType([string])]
        param(
            [Parameter(Mandatory)]
            [timespan]$Duration
        )

        return '{0:00}:{1:00}:{2:00}' -f [math]::Floor($Duration.TotalHours), $Duration.Minutes, $Duration.Seconds
    }

    function Get-SafePropertyValue {
        [CmdletBinding()]
        param(
            [AllowNull()]
            [object]$InputObject,

            [Parameter(Mandatory)]
            [string]$Name
        )

        if ($null -eq $InputObject) {
            return $null
        }

        if ($InputObject.PSObject.Properties.Name -contains $Name) {
            return $InputObject.$Name
        }

        return $null
    }

    function ConvertTo-NormalizedVersion {
        [CmdletBinding()]
        [OutputType([string])]
        param(
            [AllowEmptyString()]
            [string]$VersionText
        )

        $ParsedVersion = $null
        if ([version]::TryParse($VersionText, [ref]$ParsedVersion)) {
            return '{0}.{1}.{2}.{3}' -f $ParsedVersion.Major, $ParsedVersion.Minor, [math]::Max($ParsedVersion.Build, 0), [math]::Max($ParsedVersion.Revision, 0)
        }

        return $VersionText
    }

    function Import-CredentialMap {
        [CmdletBinding()]
        [OutputType([hashtable])]
        param(
            [Parameter(Mandatory)]
            [string]$Path
        )

        if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
            throw "Credential map not found: $Path"
        }

        [string]$ResolvedMapPath = (Resolve-Path -LiteralPath $Path).Path
        $MapFolder = Split-Path -Path $ResolvedMapPath -Parent
        $MapRows = @(Import-Csv -LiteralPath $ResolvedMapPath)

        if ($MapRows.Count -eq 0) {
            throw "Credential map is empty: $ResolvedMapPath"
        }

        $MapColumns = @($MapRows[0].PSObject.Properties.Name)
        foreach ($RequiredColumn in @('ComputerName', 'CredentialPath')) {
            if ($MapColumns -notcontains $RequiredColumn) {
                throw "Credential map must contain the columns ComputerName and CredentialPath: $ResolvedMapPath"
            }
        }

        $Map = @{}

        foreach ($MapRow in $MapRows) {
            $MapName = ([string]$MapRow.ComputerName).Trim()
            if (-not $MapName) {
                throw "Input-quality failure. Credential map has a row with a blank ComputerName: $ResolvedMapPath"
            }

            $MapKey = ($MapName -split '\.')[0]
            if ($Map.ContainsKey($MapKey)) {
                throw "Input-quality failure. Credential map lists '$MapKey' more than once: $ResolvedMapPath"
            }

            $Entry = [pscustomobject]@{
                ComputerName   = $MapName
                CredentialPath = ''
                Credential     = $null
                Error          = ''
            }

            $RawCredentialPath = ([string]$MapRow.CredentialPath).Trim()
            if ($RawCredentialPath) {
                if ([System.IO.Path]::IsPathRooted($RawCredentialPath)) {
                    $FullCredentialPath = $RawCredentialPath
                }
                else {
                    $FullCredentialPath = Join-Path -Path $MapFolder -ChildPath $RawCredentialPath
                }

                $Entry.CredentialPath = $FullCredentialPath

                try {
                    $ImportedCredential = Import-Clixml -LiteralPath $FullCredentialPath -ErrorAction Stop
                    if ($ImportedCredential -is [System.Management.Automation.PSCredential]) {
                        $Entry.Credential = $ImportedCredential
                    }
                    else {
                        $Entry.Error = "File does not contain a PSCredential: $FullCredentialPath"
                    }
                }
                catch {
                    $Entry.Error = "Cannot read or decrypt $FullCredentialPath ($($_.Exception.Message)). DPAPI files only decrypt for the user and machine that created them."
                }
            }

            $Map[$MapKey] = $Entry
        }

        return $Map
    }

    function Test-IsLocalTarget {
        [CmdletBinding()]
        [OutputType([bool])]
        param(
            [Parameter(Mandatory)]
            [string]$Name
        )

        $ShortName = ($Name -split '\.')[0]
        $LocalNames = @('localhost', '127.0.0.1', '.', $env:COMPUTERNAME)

        return ($LocalNames -contains $Name) -or ($ShortName -eq $env:COMPUTERNAME)
    }

    function Get-FailureCategory {
        [CmdletBinding()]
        [OutputType([string])]
        param(
            [Parameter(Mandatory)]
            [System.Management.Automation.ErrorRecord]$ErrorRecord
        )

        $Text = '{0} {1}' -f $ErrorRecord.Exception.Message, $ErrorRecord.FullyQualifiedErrorId

        if ($Text -match 'Access is denied|AccessDenied') {
            return 'AccessDenied'
        }

        if ($Text -match 'Kerberos|Negotiate|logon failure|user name or password|authentication') {
            return 'AuthenticationFailure'
        }

        if ($Text -match 'cannot connect|WinRM cannot complete|timed out|unreachable') {
            return 'WinRMUnavailable'
        }

        return 'SessionFailed'
    }

    function Get-InstallScopeClass {
        [CmdletBinding()]
        [OutputType([string])]
        param(
            [int]$MachineCount,
            [int]$UserCount,
            [int]$AppDataUserCount,
            [int]$UnloadedProfileCount
        )

        if ($MachineCount -gt 0 -and $UserCount -gt 0) {
            return 'MixedScope'
        }

        if ($MachineCount -gt 0) {
            return 'MachineScope'
        }

        if ($UserCount -gt 0) {
            return 'PerUserScope'
        }

        if ($AppDataUserCount -gt 0 -or $UnloadedProfileCount -gt 0) {
            return 'UnknownNeedsVerification'
        }

        return 'NotDetected'
    }

    function Get-UpgradeRecommendation {
        [CmdletBinding()]
        [OutputType([string])]
        param(
            [Parameter(Mandatory)]
            [string]$InstallScope,

            [bool]$InUse
        )

        $InUseText = ''
        if ($InUse) {
            $InUseText = 'ShareGate is in use now - schedule the upgrade after active migrations finish. '
        }

        switch ($InstallScope) {
            'MachineScope' {
                return $InUseText + 'Remote silent PERMACHINE MSI upgrade is feasible.'
            }
            'PerUserScope' {
                return $InUseText + 'Per-user install: a remote admin session would install into the wrong profile. Convert to PERMACHINE or upgrade as each user.'
            }
            'MixedScope' {
                return $InUseText + 'Both scopes present: decide on one scope and remove the other before automating.'
            }
            'UnknownNeedsVerification' {
                return $InUseText + 'No registry entry found but ShareGate data or unloaded profiles exist: verify manually.'
            }
            default {
                return $InUseText + 'ShareGate not detected on this server.'
            }
        }
    }

    # ------------------------------------------------------------------
    # Remote inventory block (Windows PowerShell 5.1 compatible).
    # Emits FLAT records with a RecordType field so remoting
    # serialization depth cannot truncate nested data.
    # ------------------------------------------------------------------
    $RemoteInventoryBlock = {
        Set-StrictMode -Version Latest
        $ErrorActionPreference = 'Stop'

        function Get-RemoteSafeValue {
            param(
                [AllowNull()]
                [object]$InputObject,

                [string]$Name
            )

            if ($null -eq $InputObject) {
                return $null
            }

            if ($InputObject.PSObject.Properties.Name -contains $Name) {
                return $InputObject.$Name
            }

            return $null
        }

        function Resolve-RemoteSidName {
            param(
                [string]$Sid
            )

            try {
                $SidObject = New-Object -TypeName System.Security.Principal.SecurityIdentifier -ArgumentList $Sid
                return [string]$SidObject.Translate([System.Security.Principal.NTAccount]).Value
            }
            catch {
                return $Sid
            }
        }

        function Get-ShareGateUninstallEntry {
            param(
                [string]$RegistryPath,
                [string]$Scope,
                [string]$Owner
            )

            if (-not (Test-Path -LiteralPath $RegistryPath)) {
                return
            }

            foreach ($Key in @(Get-ChildItem -LiteralPath $RegistryPath -ErrorAction SilentlyContinue)) {
                $Properties = $null

                try {
                    $Properties = Get-ItemProperty -LiteralPath $Key.PSPath -ErrorAction Stop
                }
                catch {
                    continue
                }

                $DisplayName = [string](Get-RemoteSafeValue -InputObject $Properties -Name 'DisplayName')

                if ([string]::IsNullOrWhiteSpace($DisplayName) -or $DisplayName -notlike '*ShareGate*') {
                    continue
                }

                [pscustomobject]@{
                    RecordType      = 'Install'
                    Source          = 'Registry'
                    Scope           = $Scope
                    Owner           = $Owner
                    DisplayName     = $DisplayName
                    Version         = [string](Get-RemoteSafeValue -InputObject $Properties -Name 'DisplayVersion')
                    Publisher       = [string](Get-RemoteSafeValue -InputObject $Properties -Name 'Publisher')
                    InstallLocation = [string](Get-RemoteSafeValue -InputObject $Properties -Name 'InstallLocation')
                    ProductCode     = [string]$Key.PSChildName
                    Path            = [string]$Key.Name
                }
            }
        }

        # --- Identity and host facts ---
        $CurrentIdentity = [System.Security.Principal.WindowsIdentity]::GetCurrent()
        $Principal = New-Object -TypeName System.Security.Principal.WindowsPrincipal -ArgumentList $CurrentIdentity
        $IsElevated = $Principal.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)

        $OsCaption = 'NotAvailable'
        try {
            $OsCaption = [string](Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop).Caption
        }
        catch {
            [pscustomobject]@{ RecordType = 'Note'; Text = "Win32_OperatingSystem query failed: $($_.Exception.Message)" }
        }

        # --- User profiles (single CIM call, reused below) ---
        $Profiles = @()
        try {
            $Profiles = @(
                Get-CimInstance -ClassName Win32_UserProfile -ErrorAction Stop |
                    Where-Object { -not $_.Special -and -not [string]::IsNullOrWhiteSpace([string]$_.LocalPath) }
            )
        }
        catch {
            [pscustomobject]@{ RecordType = 'Note'; Text = "Win32_UserProfile query failed: $($_.Exception.Message)" }
        }

        $UnloadedProfileCount = @($Profiles | Where-Object { -not $_.Loaded }).Count

        [pscustomobject]@{
            RecordType           = 'Host'
            ComputerName         = $env:COMPUTERNAME
            OSCaption            = $OsCaption
            PSVersion            = $PSVersionTable.PSVersion.ToString()
            PSEdition            = $(if ($PSVersionTable.ContainsKey('PSEdition')) { [string]$PSVersionTable['PSEdition'] } else { 'Desktop' })
            ExecutionIdentity    = [string]$CurrentIdentity.Name
            IsElevated           = [bool]$IsElevated
            ProfileCount         = @($Profiles).Count
            UnloadedProfileCount = $UnloadedProfileCount
        }

        if (-not $IsElevated) {
            [pscustomobject]@{ RecordType = 'Note'; Text = 'Session is not elevated: process owners, other-user files and modules may be incomplete.' }
        }

        if ($UnloadedProfileCount -gt 0) {
            [pscustomobject]@{ RecordType = 'Note'; Text = "$UnloadedProfileCount user hive(s) not loaded: per-user registry entries for those users are not visible; file scan still applies." }
        }

        # --- Machine-wide registrations ---
        $MachineUninstallPaths = @(
            'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall'
        )

        foreach ($UninstallPath in $MachineUninstallPaths) {
            Get-ShareGateUninstallEntry -RegistryPath $UninstallPath -Scope 'Machine' -Owner 'AllUsers'
        }

        # --- Per-user registrations in loaded hives ---
        foreach ($HiveKey in @(Get-ChildItem -LiteralPath 'Registry::HKEY_USERS' -ErrorAction SilentlyContinue)) {
            $Sid = [string]$HiveKey.PSChildName

            if ($Sid -notlike 'S-1-5-21-*' -or $Sid -like '*_Classes') {
                continue
            }

            $Owner = Resolve-RemoteSidName -Sid $Sid
            $UserUninstallPath = "Registry::HKEY_USERS\$Sid\Software\Microsoft\Windows\CurrentVersion\Uninstall"

            Get-ShareGateUninstallEntry -RegistryPath $UserUninstallPath -Scope 'User' -Owner $Owner
        }

        # --- Binary scan: Program Files (machine) and profiles (user) ---
        $ScanRoots = [System.Collections.Generic.List[object]]::new()

        foreach ($ProgramRoot in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
            if (-not [string]::IsNullOrWhiteSpace($ProgramRoot)) {
                $ScanRoots.Add([pscustomobject]@{ Root = $ProgramRoot; Scope = 'Machine'; Owner = 'AllUsers' })
            }
        }

        foreach ($UserProfile in $Profiles) {
            [string]$ProfilePath = $UserProfile.LocalPath
            $Owner = Resolve-RemoteSidName -Sid ([string]$UserProfile.SID)
            $LocalAppData = Join-Path -Path $ProfilePath -ChildPath 'AppData\Local'

            $ScanRoots.Add([pscustomobject]@{ Root = $LocalAppData; Scope = 'User'; Owner = $Owner })

            $ShareGateDataPath = Join-Path -Path $LocalAppData -ChildPath 'Sharegate'
            if (Test-Path -LiteralPath $ShareGateDataPath) {
                [pscustomobject]@{
                    RecordType = 'AppData'
                    Owner      = $Owner
                    Path       = $ShareGateDataPath
                }
            }
        }

        foreach ($ScanRoot in $ScanRoots) {
            if (-not (Test-Path -LiteralPath $ScanRoot.Root)) {
                continue
            }

            $FoundFiles = @(
                Get-ChildItem -LiteralPath $ScanRoot.Root -Filter 'ShareGate.exe' -File -Recurse -Depth 3 -ErrorAction SilentlyContinue |
                    Where-Object { $_.Name -eq 'ShareGate.exe' }
            )

            foreach ($FoundFile in $FoundFiles) {
                [pscustomobject]@{
                    RecordType      = 'Install'
                    Source          = 'File'
                    Scope           = $ScanRoot.Scope
                    Owner           = $ScanRoot.Owner
                    DisplayName     = 'ShareGate.exe'
                    Version         = [string]$FoundFile.VersionInfo.ProductVersion
                    Publisher       = [string]$FoundFile.VersionInfo.CompanyName
                    InstallLocation = [string]$FoundFile.DirectoryName
                    ProductCode     = ''
                    Path            = [string]$FoundFile.FullName
                }
            }
        }

        # --- In-use detection: ShareGate UI/processes ---
        $ShareGateProcesses = @()
        try {
            if ($IsElevated) {
                $ShareGateProcesses = @(Get-Process -Name 'ShareGate*' -IncludeUserName -ErrorAction SilentlyContinue)
            }
            else {
                $ShareGateProcesses = @(Get-Process -Name 'ShareGate*' -ErrorAction SilentlyContinue)
            }
        }
        catch {
            [pscustomobject]@{ RecordType = 'Note'; Text = "ShareGate process query failed: $($_.Exception.Message)" }
        }

        foreach ($ShareGateProcess in $ShareGateProcesses) {
            [pscustomobject]@{
                RecordType  = 'Process'
                Kind        = 'ShareGateProcess'
                ProcessName = [string]$ShareGateProcess.ProcessName
                ProcessId   = [int]$ShareGateProcess.Id
                UserName    = [string](Get-RemoteSafeValue -InputObject $ShareGateProcess -Name 'UserName')
            }
        }

        # --- In-use detection: PowerShell hosts with a ShareGate module loaded ---
        $HostProcesses = @(Get-Process -Name 'powershell', 'pwsh', 'powershell_ise' -ErrorAction SilentlyContinue)

        foreach ($HostProcess in $HostProcesses) {
            if ($HostProcess.Id -eq $PID) {
                continue
            }

            $LoadedModules = @()
            try {
                $LoadedModules = @($HostProcess.Modules | Where-Object { $_.ModuleName -like 'Sharegate*' })
            }
            catch {
                [pscustomobject]@{ RecordType = 'Note'; Text = "Could not inspect modules of $($HostProcess.ProcessName) PID $($HostProcess.Id)." }
                continue
            }

            if ($LoadedModules.Count -gt 0) {
                [pscustomobject]@{
                    RecordType  = 'Process'
                    Kind        = 'PowerShellWithShareGateModule'
                    ProcessName = [string]$HostProcess.ProcessName
                    ProcessId   = [int]$HostProcess.Id
                    UserName    = ''
                }
            }
        }
    }
}

process {
    if ($PSCmdlet.ParameterSetName -eq 'ByName') {
        foreach ($Name in $ComputerName) {
            if (-not [string]::IsNullOrWhiteSpace($Name)) {
                $TargetNames.Add($Name.Trim())
            }
        }
    }
}

end {
    if ($Version.IsPresent) {
        return
    }

    # ------------------------------------------------------------------
    # Output folder and log
    # ------------------------------------------------------------------
    if (-not (Test-Path -LiteralPath $OutputDirectory)) {
        $null = New-Item -Path $OutputDirectory -ItemType Directory -Force
    }

    [string]$ResolvedOutputDirectory = (Resolve-Path -LiteralPath $OutputDirectory).Path
    $RunStamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $script:LogPath = Join-Path -Path $ResolvedOutputDirectory -ChildPath "$ScriptName-$RunStamp.log"
    $SummaryCsvPath = Join-Path -Path $ResolvedOutputDirectory -ChildPath "$ScriptName-Summary-$RunStamp.csv"
    $DetailCsvPath = Join-Path -Path $ResolvedOutputDirectory -ChildPath "$ScriptName-Installs-$RunStamp.csv"

    $RunStartTime = Get-Date

    $ReportZone = $null
    $ReportZoneWarning = ''
    try {
        $ReportZone = [System.TimeZoneInfo]::FindSystemTimeZoneById($ReportTimeZone)
    }
    catch {
        $ReportZoneWarning = "Time zone '$ReportTimeZone' not found; recording local time and UTC only."
    }

    Write-ScriptLog -Message "===== $ScriptName v$ScriptVersion starting (read-only) =====" -Level INFO
    Write-ScriptLog -Message "Started : $(Get-RunClockText -Moment $RunStartTime -ReportZone $ReportZone)" -Level INFO
    if ($ReportZoneWarning) {
        Write-ScriptLog -Message $ReportZoneWarning -Level WARN
    }
    Write-ScriptLog -Message "Caller: $([System.Security.Principal.WindowsIdentity]::GetCurrent().Name) on $env:COMPUTERNAME, PowerShell $($PSVersionTable.PSVersion)" -Level INFO

    try {

        # ------------------------------------------------------------------
        # Input loading and validation
        # ------------------------------------------------------------------
        if ($PSCmdlet.ParameterSetName -eq 'ByFile') {
            if (-not (Test-Path -LiteralPath $InputPath -PathType Leaf)) {
                throw "Input file not found: $InputPath"
            }

            [string]$ResolvedInputPath = (Resolve-Path -LiteralPath $InputPath).Path
            $Extension = [System.IO.Path]::GetExtension($ResolvedInputPath).ToLowerInvariant()

            switch ($Extension) {
                '.txt' {
                    foreach ($Line in @(Get-Content -LiteralPath $ResolvedInputPath)) {
                        $Trimmed = ([string]$Line).Trim()
                        if ($Trimmed -and -not $Trimmed.StartsWith('#')) {
                            $TargetNames.Add($Trimmed)
                        }
                    }
                }
                '.csv' {
                    $CsvRows = @(Import-Csv -LiteralPath $ResolvedInputPath)
                    if ($CsvRows.Count -gt 0 -and -not ($CsvRows[0].PSObject.Properties.Name -contains 'ComputerName')) {
                        throw "CSV input must contain a column named ComputerName: $ResolvedInputPath"
                    }
                    foreach ($Row in $CsvRows) {
                        $Trimmed = ([string]$Row.ComputerName).Trim()
                        if ($Trimmed) {
                            $TargetNames.Add($Trimmed)
                        }
                    }
                }
                default {
                    throw "Unsupported input file type '$Extension'. Use .txt or .csv."
                }
            }
        }

        $UniqueTargets = @($TargetNames | Sort-Object -Unique)
        $DuplicateCount = $TargetNames.Count - $UniqueTargets.Count

        if ($DuplicateCount -gt 0) {
            Write-ScriptLog -Message "Input contained $DuplicateCount duplicate name(s); duplicates ignored." -Level WARN
        }

        if ($UniqueTargets.Count -eq 0) {
            throw 'No target servers supplied.'
        }

        $InvalidNames = @($UniqueTargets | Where-Object { $_ -ne '.' -and $_ -notmatch '^[A-Za-z0-9]([A-Za-z0-9\-\.]*[A-Za-z0-9])?$' })
        if ($InvalidNames.Count -gt 0) {
            throw "Input-quality failure. Malformed server name(s): $($InvalidNames -join ', ')"
        }

        Write-ScriptLog -Message "Targets ($($UniqueTargets.Count)): $($UniqueTargets -join ', ')" -Level INFO
        Write-ScriptLog -Message "WinRM authentication: $Authentication" -Level INFO

        $CallerIdentityName = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
        $CredentialMap = $null

        if ($AccountMapPath) {
            $CredentialMap = Import-CredentialMap -Path $AccountMapPath
            $UsableEntries = @($CredentialMap.Values | Where-Object { $null -ne $_.Credential })
            $BrokenEntries = @($CredentialMap.Values | Where-Object { $_.Error })

            Write-ScriptLog -Message "Credential map loaded: $($CredentialMap.Count) row(s), $($UsableEntries.Count) credential(s) decrypted, $($BrokenEntries.Count) unusable." -Level INFO

            foreach ($BrokenEntry in $BrokenEntries) {
                Write-ScriptLog -Message "Credential map entry for $($BrokenEntry.ComputerName) is unusable: $($BrokenEntry.Error)" -Level WARN
            }
        }

        # ------------------------------------------------------------------
        # Per-target inventory
        # ------------------------------------------------------------------
        $SummaryRows = [System.Collections.Generic.List[object]]::new()
        $DetailRows = [System.Collections.Generic.List[object]]::new()
        $TargetIndex = 0

        foreach ($TargetName in $UniqueTargets) {
            $TargetIndex++
            $PercentComplete = [int](($TargetIndex - 1) / $UniqueTargets.Count * 100)
            Write-Progress -Activity "$ScriptName v$ScriptVersion" -Status "[$TargetIndex/$($UniqueTargets.Count)] $TargetName" -PercentComplete $PercentComplete

            $Row = [ordered]@{
                CheckedAt            = (Get-Date).ToString('o')
            InputName            = $TargetName
                ResolvedName         = ''
                IsLocal              = $false
                CredentialSource     = ''
                CredentialUser       = ''
                LabelMismatch        = $false
                Status               = 'Failed'
                FailureCategory      = ''
                FailureDetail        = ''
                ExecutionIdentity    = ''
                IsElevated           = ''
                TargetPSVersion      = ''
                OSCaption            = ''
                MachineInstallCount  = 0
                UserInstallCount     = 0
                Versions             = ''
                UserInstallOwners    = ''
                AppDataUsers         = ''
                InUse                = $false
                InUseDetail          = ''
                InstallScope         = 'Unknown'
                Recommendation       = ''
                Notes                = ''
            }

            $Session = $null

            try {
                $IsLocal = Test-IsLocalTarget -Name $TargetName
                $Row.IsLocal = $IsLocal

                # --- Credential selection ---
                $TargetCredential = $null

                if ($IsLocal) {
                    $Row.CredentialSource = 'CurrentIdentity (local)'
                    $Row.CredentialUser = $CallerIdentityName
                }
                else {
                    $MapKey = ($TargetName -split '\.')[0]
                    $MapEntry = $null

                    if ($null -ne $CredentialMap -and $CredentialMap.ContainsKey($MapKey)) {
                        $MapEntry = $CredentialMap[$MapKey]
                    }

                    if ($null -ne $MapEntry -and $MapEntry.Error) {
                        $Row.FailureCategory = 'CredentialFileError'
                        $Row.FailureDetail = $MapEntry.Error
                        throw $MapEntry.Error
                    }

                    if ($null -ne $MapEntry -and $null -ne $MapEntry.Credential) {
                        $TargetCredential = $MapEntry.Credential
                        $Row.CredentialSource = 'Map'
                    }
                    elseif ($Credential) {
                        $TargetCredential = $Credential
                        $Row.CredentialSource = 'Parameter'
                    }
                    else {
                        $Row.CredentialSource = 'CurrentIdentity'
                        if ($null -ne $CredentialMap) {
                            Write-ScriptLog -Message "$TargetName has no usable credential map entry; using the current identity." -Level WARN
                        }
                    }

                    if ($null -ne $TargetCredential) {
                        $Row.CredentialUser = $TargetCredential.UserName
                    }
                    else {
                        $Row.CredentialUser = $CallerIdentityName
                    }
                }

                # --- DNS ---
                if ($IsLocal) {
                    $Row.ResolvedName = $env:COMPUTERNAME
                }
                else {
                    try {
                        $Row.ResolvedName = [string][System.Net.Dns]::GetHostEntry($TargetName).HostName
                    }
                    catch {
                        $Row.FailureCategory = 'DnsFailure'
                        $Row.FailureDetail = $_.Exception.Message
                        throw
                    }

                    $InputShort = ($TargetName -split '\.')[0]
                    $ResolvedShort = ($Row.ResolvedName -split '\.')[0]
                    if ($InputShort -ne $ResolvedShort) {
                        $Row.LabelMismatch = $true
                        Write-ScriptLog -Message "$TargetName resolves to $($Row.ResolvedName) (label/hostname mismatch - data-quality finding)." -Level WARN
                    }
                }

                # --- WinRM + inventory ---
                $Records = @()

                if ($IsLocal) {
                    Write-ScriptLog -Message "$TargetName is the local machine - running inventory locally without WinRM." -Level INFO
                    $Records = @(& $RemoteInventoryBlock)
                }
                else {
                    try {
                        $null = Test-WSMan -ComputerName $Row.ResolvedName -ErrorAction Stop
                    }
                    catch {
                        $Row.FailureCategory = 'WinRMUnavailable'
                        $Row.FailureDetail = $_.Exception.Message
                        throw
                    }

                    $SessionParams = @{
                        ComputerName   = $Row.ResolvedName
                        Authentication = $Authentication
                        ErrorAction    = 'Stop'
                    }
                    if ($null -ne $TargetCredential) {
                        $SessionParams.Credential = $TargetCredential
                    }

                    try {
                        $Session = New-PSSession @SessionParams
                    }
                    catch {
                        $Row.FailureCategory = Get-FailureCategory -ErrorRecord $_
                        $Row.FailureDetail = $_.Exception.Message
                        throw
                    }

                    try {
                        $Records = @(Invoke-Command -Session $Session -ScriptBlock $RemoteInventoryBlock -ErrorAction Stop)
                    }
                    catch {
                        $Row.FailureCategory = 'InventoryFailed'
                        $Row.FailureDetail = $_.Exception.Message
                        throw
                    }
                }

                # --- Interpret records ---
                $HostRecord = @($Records | Where-Object { (Get-SafePropertyValue -InputObject $_ -Name 'RecordType') -eq 'Host' }) | Select-Object -First 1
                $InstallRecords = @($Records | Where-Object { (Get-SafePropertyValue -InputObject $_ -Name 'RecordType') -eq 'Install' })
                $AppDataRecords = @($Records | Where-Object { (Get-SafePropertyValue -InputObject $_ -Name 'RecordType') -eq 'AppData' })
                $ProcessRecords = @($Records | Where-Object { (Get-SafePropertyValue -InputObject $_ -Name 'RecordType') -eq 'Process' })
                $NoteRecords = @($Records | Where-Object { (Get-SafePropertyValue -InputObject $_ -Name 'RecordType') -eq 'Note' })

                if ($null -eq $HostRecord) {
                    $Row.FailureCategory = 'InventoryFailed'
                    $Row.FailureDetail = 'Inventory block returned no Host record.'
                    throw $Row.FailureDetail
                }

                $Row.ExecutionIdentity = [string]$HostRecord.ExecutionIdentity
                $Row.IsElevated = [string]$HostRecord.IsElevated
                $Row.TargetPSVersion = '{0} {1}' -f $HostRecord.PSVersion, $HostRecord.PSEdition
                $Row.OSCaption = [string]$HostRecord.OSCaption

                $MachineInstalls = @($InstallRecords | Where-Object { $_.Scope -eq 'Machine' })
                $UserInstalls = @($InstallRecords | Where-Object { $_.Scope -eq 'User' })

                $Row.MachineInstallCount = $MachineInstalls.Count
                $Row.UserInstallCount = $UserInstalls.Count
                $Row.Versions = (@($InstallRecords | Where-Object { $_.Version } | ForEach-Object { ConvertTo-NormalizedVersion -VersionText $_.Version } | Sort-Object -Unique) -join '; ')
                $Row.UserInstallOwners = (@($UserInstalls | ForEach-Object { $_.Owner } | Sort-Object -Unique) -join '; ')
                $Row.AppDataUsers = (@($AppDataRecords | ForEach-Object { $_.Owner } | Sort-Object -Unique) -join '; ')

                if ($ProcessRecords.Count -gt 0) {
                    $Row.InUse = $true
                    $Row.InUseDetail = (@($ProcessRecords | ForEach-Object { '{0}:{1} PID {2} {3}' -f $_.Kind, $_.ProcessName, $_.ProcessId, $_.UserName }) -join '; ')
                }

                $Row.Notes = (@($NoteRecords | ForEach-Object { $_.Text }) -join ' | ')

                $Row.InstallScope = Get-InstallScopeClass `
                    -MachineCount $MachineInstalls.Count `
                    -UserCount $UserInstalls.Count `
                    -AppDataUserCount $AppDataRecords.Count `
                    -UnloadedProfileCount ([int]$HostRecord.UnloadedProfileCount)

                $Row.Recommendation = Get-UpgradeRecommendation -InstallScope $Row.InstallScope -InUse ([bool]$Row.InUse)
                $Row.Status = 'Inventoried'

                foreach ($Install in $InstallRecords) {
                    $DetailRows.Add([pscustomobject]@{
                        InputName       = $TargetName
                        ResolvedName    = $Row.ResolvedName
                        Source          = $Install.Source
                        Scope           = $Install.Scope
                        Owner           = $Install.Owner
                        DisplayName     = $Install.DisplayName
                        Version         = $Install.Version
                        NormalizedVersion = ConvertTo-NormalizedVersion -VersionText ([string]$Install.Version)
                        Publisher       = $Install.Publisher
                        InstallLocation = $Install.InstallLocation
                        ProductCode     = $Install.ProductCode
                        Path            = $Install.Path
                    })
                }

                Write-ScriptLog -Message ("{0}: scope={1}; versions=[{2}]; inUse={3}; elevated={4}" -f $TargetName, $Row.InstallScope, $Row.Versions, $Row.InUse, $Row.IsElevated) -Level SUCCESS
            }
            catch {
                if (-not $Row.FailureCategory) {
                    $Row.FailureCategory = 'Unexpected'
                    $Row.FailureDetail = $_.Exception.Message
                }
                $Row.Recommendation = 'Resolve the connection/inventory failure before planning an upgrade on this server.'
                Write-ScriptLog -Message "$TargetName failed [$($Row.FailureCategory)]: $($Row.FailureDetail)" -Level ERROR
            }
            finally {
                if ($null -ne $Session) {
                    Remove-PSSession -Session $Session -ErrorAction SilentlyContinue
                }
                $SummaryRows.Add([pscustomobject]$Row)
            }
        }

        Write-Progress -Activity "$ScriptName v$ScriptVersion" -Completed

        # ------------------------------------------------------------------
        # Safety assertions before writing reports
        # ------------------------------------------------------------------
        if ($SummaryRows.Count -ne $UniqueTargets.Count) {
            throw "Assertion failed: $($SummaryRows.Count) summary rows for $($UniqueTargets.Count) targets. Reports not written."
        }

        $UnclassifiedRows = @($SummaryRows | Where-Object { $_.Status -eq 'Inventoried' -and $_.InstallScope -eq 'Unknown' })
        if ($UnclassifiedRows.Count -gt 0) {
            throw "Assertion failed: inventoried server(s) without a scope classification: $($UnclassifiedRows.InputName -join ', ')"
        }

        $SummaryRows | Export-Csv -LiteralPath $SummaryCsvPath -Encoding utf8NoBOM
        $DetailRows | Export-Csv -LiteralPath $DetailCsvPath -Encoding utf8NoBOM

        # ------------------------------------------------------------------
        # Closing summary (state-aware)
        # ------------------------------------------------------------------
        $Inventoried = @($SummaryRows | Where-Object { $_.Status -eq 'Inventoried' })
        $Failed = @($SummaryRows | Where-Object { $_.Status -ne 'Inventoried' })
        $InUseRows = @($Inventoried | Where-Object { $_.InUse })
        $DistinctVersions = @($Inventoried | Where-Object { $_.Versions } | ForEach-Object { $_.Versions -split '; ' } | Sort-Object -Unique)

        Write-ScriptLog -Message '----- Summary -----' -Level INFO
        Write-ScriptLog -Message "Total: $($SummaryRows.Count)  Inventoried: $($Inventoried.Count)  Failed: $($Failed.Count)  InUse: $($InUseRows.Count)" -Level INFO

        foreach ($ScopeGroup in @($Inventoried | Group-Object -Property InstallScope)) {
            Write-ScriptLog -Message ("{0}: {1} ({2})" -f $ScopeGroup.Name, $ScopeGroup.Count, (@($ScopeGroup.Group | ForEach-Object { $_.InputName }) -join ', ')) -Level INFO
        }

        Write-ScriptLog -Message "Distinct ShareGate versions seen: $(if ($DistinctVersions.Count) { $DistinctVersions -join ', ' } else { 'none' })" -Level INFO

        foreach ($FailedRow in $Failed) {
            Write-ScriptLog -Message "FAILED $($FailedRow.InputName) [$($FailedRow.FailureCategory)]: $($FailedRow.FailureDetail)" -Level ERROR
        }

        $AllMachineScope = ($Inventoried.Count -gt 0) -and (@($Inventoried | Where-Object { $_.InstallScope -ne 'MachineScope' }).Count -eq 0)

        if ($Failed.Count -gt 0) {
            Write-ScriptLog -Message 'Next: fix the failed targets (see FailureCategory) and rerun this inventory for them before planning the upgrade.' -Level WARN
        }
        elseif ($AllMachineScope -and $InUseRows.Count -eq 0) {
            Write-ScriptLog -Message 'All servers use a machine-wide install and none are in use: a remote PERMACHINE MSI upgrade is feasible.' -Level SUCCESS
        }
        elseif ($AllMachineScope) {
            Write-ScriptLog -Message 'All servers are machine-wide installs, but some are in use: schedule the upgrade window after active migrations finish.' -Level WARN
        }
        else {
            Write-ScriptLog -Message 'Not every server is a machine-wide install: review InstallScope/Recommendation before choosing the upgrade approach.' -Level WARN
        }

        Write-ScriptLog -Message "Summary CSV : $SummaryCsvPath" -Level INFO
        Write-ScriptLog -Message "Installs CSV: $DetailCsvPath" -Level INFO
        Write-ScriptLog -Message "Log         : $script:LogPath" -Level INFO
    }
    finally {
        $RunEndTime = Get-Date
        Write-ScriptLog -Message "Finished: $(Get-RunClockText -Moment $RunEndTime -ReportZone $ReportZone)" -Level INFO
        Write-ScriptLog -Message "Elapsed : $(Format-Elapsed -Duration ($RunEndTime - $RunStartTime))" -Level INFO
        Write-ScriptLog -Message "===== $ScriptName v$ScriptVersion finished =====" -Level INFO
    }
}

# End of Script
