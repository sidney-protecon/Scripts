<#
.SYNOPSIS
    Upgrades machine-wide ShareGate Migrate installations on migration servers from one host,
    optionally closing idle PowerShell windows first and reopening ShareGate afterwards.

.DESCRIPTION
    The installer is obtained first, once per run:

      - By default (-TargetVersion Latest) the newest documented version is
        read from ShareGate's public release notes page. The script then
        probes ShareGate's download host for newer, not-yet-documented
        releases (next patch numbers, then the next month's series) and uses
        the highest one that exists, matching what ShareGate's in-app
        updater offers. -DocumentedOnly skips the probe. The MSI is
        downloaded using the observed file-name pattern
        (ShareGate.<version>.msi). Neither the page nor the pattern is a
        documented API, so any lookup or download failure stops the run
        before a server is touched.
      - -TargetVersion 26.10.3 pins a specific version (no release-notes
        lookup).
      - -MsiPath uses a local MSI instead (offline override).

    Downloads are cached in -InstallerCacheDirectory and reused. Every MSI,
    downloaded or supplied, must carry a Valid Authenticode signature from
    -ExpectedSigner, and its ProductVersion must match the requested
    version. A -WhatIf run still downloads to the local cache so the preview
    can verify the package; nothing is changed on any server.

    For each target server (for example SERVER01 .. SERVER10) the
    script:

      1. Reads the installed ShareGate Migrate version (HKLM) and compares it
         to the ProductVersion read from the supplied MSI file.
      2. Skips the server when it is already at (or above) the target version.
         With -InstallIfMissing, a server with no machine-wide install gets a
         fresh all-users install (skipped when a per-user ShareGate.exe is
         found in a profile).
      3. Checks whether ShareGate is in use. Sampling uses two consecutive
         windows of -IdleSampleSeconds each, per process. Signals that mean
         BUSY:
           - a sampled process used more CPU than -IdleCpuPercentThreshold;
           - a sampled process kept I/O (file, network and device) above
             -BusyIoKBPerWindow in BOTH windows. Shorter or smaller I/O is
             reported (quiet, steady-timer, burst) but is not busy: on the
             Windows Server 2025 migration servers the per-process I/O
             counters are shared by processes of the same session (7 Dec
             2026: identical figures on ShareGate and PowerShell processes of
             one account; idle servers showed bursts up to 12 MB and steady
             reads up to 29 MB per 30 s), while a ShareGate copy moves tens of
             MB per second;
           - files other than ShareGate's internal *.sdb store files in the
             process owner's AppData\Local\Sharegate folder were written
             during the sampling window (or within -RecentWriteMinutes when
             set above 0). An idle ShareGate rewrites *.sdb files on its own
             (confirmed idle on SERVER03, SERVER07, SERVER10), so those are logged but
             not counted;
           - a PowerShell host has a ShareGate module loaded (with
             -StopIdlePowerShell: a host with the module loaded whose own
             CPU or I/O shows activity; ShareGate copies run inside the
             host that loaded the module).
         Anything that cannot be determined (uninspectable PowerShell host,
         unresolvable process owner) is treated as UNKNOWN and the server is
         skipped. Busy and unknown servers are never touched.
      4. If ShareGate is open but idle, stops it only when -StopIdleShareGate
         is supplied. With -StopIdlePowerShell, idle PowerShell windows
         (powershell.exe, pwsh.exe, ISE) in every session are closed too:
         ShareGate's updater refuses to run while PowerShell is open
         (CO-150-131). A busy PowerShell window with the ShareGate module
         makes the server busy (skipped); a busy one without the module is
         left running and reported. The script's own console and its
         parent processes are never closed. Remote windows in other users'
         sessions cannot be closed gracefully over WinRM, so stopping
         means terminating the process. Any unsaved UI state or unsaved
         console work in that window is lost.
      5. Copies the MSI to the server, verifies its SHA256 hash, and runs
         msiexec silently with ShareGate's documented all-users properties:
           /i <msi> /qn /norestart SHAREGATEINSTALLSCOPE=PERMACHINE
           RESTARTEDASADMIN=1 ALLUSERS=1 /l*v <log>
      6. Interprets the msiexec exit code (0 success, 3010 success with
         reboot required, anything else failure), copies the MSI log back,
         and re-reads the installed version from the registry and from
         ShareGate.exe to verify the result independently.
      7. With -ClearPendingSelfUpdate, removes ShareGate in-app update
         installers (AppData\Local\Sharegate\PendingUpdates) that are not
         newer than the installed version, so ShareGate does not offer the
         same update again with a UAC prompt.
      8. With -RestartShareGate, reopens ShareGate in the desktop session
         of each account whose ShareGate was stopped (or every logged-on
         account with -RestartShareGateFor AllLoggedOn), through a
         one-time scheduled task that hands ShareGate.exe to the user's
         own shell and is then removed; the new process is verified.
         Opening the app also completes the per-user data update that
         ShareGate PowerShell commands need after an upgrade.
      9. When msiexec returns 3010, schedules a restart only if
         -RestartIfRequired is supplied (never for the local machine).

    No UAC prompt is involved: the in-app updater asks for elevation
    because it runs as the signed-in user; this script runs msiexec
    silently in an elevated remote session.

    Re-running is safe: servers already at the target version are reported
    as AlreadyCompliant and nothing is changed. No checkpoint file is needed
    because the installed version is the checkpoint.

    Remote work runs in the target's default remoting endpoint (normally
    Windows PowerShell 5.1); those blocks are 5.1-compatible.

.PARAMETER ComputerName
    One or more target server names or FQDNs. Accepts pipeline input.

.PARAMETER InputPath
    A .txt file (one name per line) or a .csv file with a ComputerName column.
    The account map CSV can be used here.

.PARAMETER TargetVersion
    'Latest' (default) or a specific version such as 26.10.3. Ignored when
    -MsiPath is supplied; supplying both is an error.

.PARAMETER DocumentedOnly
    With -TargetVersion Latest, use the newest version on the release notes
    page and do not probe the download host for undocumented releases.

.PARAMETER MsiPath
    Optional local path to a ShareGate Migrate .msi to deploy instead of
    downloading. Its ProductName must contain ShareGate, its signature must
    be valid from -ExpectedSigner, and its ProductVersion becomes the target.

.PARAMETER InstallerCacheDirectory
    Folder for downloaded installers. Defaults to .\Installers next to the
    script.

.PARAMETER ExpectedSigner
    Required Authenticode signer common name. Default
    'Workleap Technologies Inc.' (ShareGate's publisher, verified on the
    26.10.3 MSI).

.PARAMETER AccountMapPath
    CSV with ComputerName and CredentialPath columns mapping each server to
    its own Export-Clixml PSCredential file (relative paths resolve against
    the CSV's folder). All files are decrypted and validated before any
    server is contacted.

.PARAMETER Credential
    Fallback credential for remote targets that have no map entry.

.PARAMETER Authentication
    WinRM authentication: Kerberos (default) or Negotiate.

.PARAMETER StopIdleShareGate
    Allows the script to stop ShareGate processes that were verified idle.
    Without it, idle-but-open servers are skipped and reported as InUseIdle.

.PARAMETER BusyIoKBPerWindow
    I/O (KB) a sampled process must exceed in BOTH sampling windows to
    count as busy on I/O alone. Default 65536 (64 MB per window).

.PARAMETER InstallIfMissing
    Installs the target version for all users on servers where no
    machine-wide ShareGate Migrate is registered. Skipped when a per-user
    ShareGate.exe is found in any profile's AppData\Local.

.PARAMETER PendingProfileFilter
    Required with -ClearPendingSelfUpdate: profile folder name patterns
    (wildcards allowed, for example 'SVC_MIG*') whose waiting in-app update
    installers may be removed. Other users' profiles are never touched.

.PARAMETER StopIdlePowerShell
    Samples every PowerShell host on the target (CPU and I/O, two
    windows) and closes the idle ones before the upgrade. A host with the
    ShareGate module loaded that shows activity blocks the server
    (InUseBusy); an active host without the module is left running and
    reported. Without this switch any host with the ShareGate module
    loaded blocks the server (1.6.0 behaviour) and no PowerShell window
    is closed. With -AssumeIdle, all PowerShell hosts on that server are
    closed without sampling.

.PARAMETER RestartShareGate
    After a verified upgrade (msiexec 0), reopens ShareGate in the
    desktop session of the accounts chosen by -RestartShareGateFor. An
    account that is not logged on (connected or disconnected) is
    reported as NotLoggedOn. Skipped when a server restart is pending.

.PARAMETER RestartShareGateFor
    StoppedOwners (default): the accounts whose ShareGate this run
    stopped. AllLoggedOn: every account with a desktop session on the
    server.

.PARAMETER RelaunchWaitSeconds
    How long to wait for the reopened ShareGate process per account.
    Default 90.

.PARAMETER ClearPendingSelfUpdate
    After a verified upgrade, removes waiting in-app update installers
    (ShareGate.<version>.msi in each profile's
    AppData\Local\Sharegate\PendingUpdates) that are not newer than the
    installed version, in profiles matching -PendingProfileFilter only.
    Waiting installers are always reported.

.PARAMETER RestartIfRequired
    Schedules a restart (60 second delay) on remote servers where msiexec
    returned 3010. Never applied to the local machine.

.PARAMETER IdleSampleSeconds
    Length of each of the two consecutive sampling windows per server.
    Default 30 (60 seconds of sampling per server with ShareGate open).

.PARAMETER IdleCpuPercentThreshold
    Per-process CPU percentage (of total machine capacity) above which
    ShareGate is considered busy. Default 2.

.PARAMETER SteadyIoTolerancePercent
    Maximum difference between the two windows' I/O, as a percentage, for a
    process with no writes to count as a steady timer pattern (idle).
    Default 1.

.PARAMETER SteadyWriteToleranceKB
    Maximum process write volume (KB, over both windows) that still allows
    the steady-timer (idle) verdict. Default 256. An idle ShareGate on
    SERVER07 wrote 19.9 KB (an .sdb housekeeping save).

.PARAMETER AssumeIdle
    Server names the operator has personally confirmed are not running a
    copy. Activity sampling is skipped for them, and their ShareGate
    processes are stopped (still requires -StopIdleShareGate) and upgraded.
    A PowerShell host with a ShareGate module loaded still blocks the
    server. Logged as an operator assertion.

.PARAMETER RecentWriteMinutes
    0 (default): only app data writes during the sampling window count as
    busy. Greater than 0: writes within that many minutes count as busy.
    An idle ShareGate rewrites userdata\cache\*.sdb about every 10 minutes
    (observed on SERVER03), so a look-back of 10 or more minutes flags idle
    servers as busy.

.PARAMETER IdleIoKBThreshold
    Total I/O (KB) by ShareGate processes during the sampling window above
    which ShareGate is considered busy. Default 1024 (1 MB per sample).

.PARAMETER InstallTimeoutMinutes
    Maximum time to wait for msiexec per server. Default 30.

.PARAMETER OutputDirectory
    Folder for the log, transcript, MSI logs, and CSV results. Defaults to
    .\Logs next to the script.

.PARAMETER ReportTimeZone
    Windows time zone ID used, in addition to the server's local time and
    UTC, for the run start/finish timestamps. Default 'Eastern Standard
    Time' (follows EST/EDT automatically). If the ID is not found, local
    time and UTC are still recorded.

.PARAMETER Version
    Prints the script version and exits. Alias: -v

.EXAMPLE
    $Map = "$HOME\Documents\Migration\ServiceAccountCredentials\GateCredentialMap.csv"
    .\Update-ShareGateFleet.ps1 -ComputerName SERVER03 -AccountMapPath $Map -StopIdleShareGate -WhatIf

    Pilot preview on one server: resolves the latest version, downloads and
    verifies the MSI into the local cache, reports the planned action, and
    changes nothing on the server.

.EXAMPLE
    .\Update-ShareGateFleet.ps1 -InputPath $Map -AccountMapPath $Map -StopIdleShareGate -RestartIfRequired

    Upgrades every out-of-date server to the latest release where ShareGate
    is closed or verified idle, and schedules a restart on remote servers
    that report 3010. Busy servers are skipped.

.EXAMPLE
    .\Update-ShareGateFleet.ps1 -InputPath $Map -AccountMapPath $Map -StopIdleShareGate -StopIdlePowerShell -ClearPendingSelfUpdate -RestartShareGate -WhatIf

    Preview of the full sequence on every server: which ShareGate
    processes and PowerShell windows would be closed, which are busy, and
    for whom ShareGate would be reopened. Changes nothing.

.EXAMPLE
    .\Update-ShareGateFleet.ps1 -InputPath $Map -AccountMapPath $Map -StopIdleShareGate -StopIdlePowerShell -ClearPendingSelfUpdate -RestartShareGate

    Closes idle ShareGate and PowerShell windows, upgrades to the latest
    release, removes waiting in-app update installers and reopens
    ShareGate for the accounts it was closed for. Busy servers are
    skipped.

.EXAMPLE
    .\Update-ShareGateFleet.ps1 -InputPath $Map -AccountMapPath $Map -StopIdleShareGate -StopIdlePowerShell -RestartShareGate -InstallIfMissing -ClearPendingSelfUpdate -PendingProfileFilter 'SVC_MIG*'

    Same, and also installs ShareGate on servers where it is missing and
    removes stale in-app update installers from the SVC_MIG* service
    account profiles only.

.EXAMPLE
    .\Update-ShareGateFleet.ps1 -InputPath $Map -AccountMapPath $Map -TargetVersion 26.10.3 -StopIdleShareGate

    Pins the fleet to 26.10.3 regardless of newer releases.

.EXAMPLE
    .\Update-ShareGateFleet.ps1 -InputPath $Map -AccountMapPath $Map -MsiPath .\ShareGate.26.10.3.msi -StopIdleShareGate

    Uses a local MSI instead of downloading.

.EXAMPLE
    .\Update-ShareGateFleet.ps1 -v

    Prints the script version and exits.

.NOTES
    Version : 1.7.2
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written authorization from ProteconCorp, LLC.
    Updated : 2026-12-08
    Changes :
      - 1.7.2 - Client-neutral help and history: server and account names
                replaced with SERVER01..SERVER10 and svcNN; full attribution
                block. No code change. History with the real names is kept
                in the client project folder.
      - 1.7.1 - Activity check from the 7 Dec fleet run: 7 idle servers
                were skipped as busy because per-process I/O counters on
                Windows Server 2025 are shared by processes of one session
                (identical figures across processes; a 19.9 KB .sdb save
                showed on a PowerShell window). Busy now means the process's
                own CPU above -IdleCpuPercentThreshold, or I/O above the new
                -BusyIoKBPerWindow (default 64 MB) in BOTH windows; other I/O
                is reported as quiet, steady-timer or burst. Busy reasons
                name the signal. -ClearPendingSelfUpdate now requires
                -PendingProfileFilter so only the named profiles are cleaned
                (another user's profile held old installers). New
                -InstallIfMissing: fresh all-users install where none is
                registered (SERVER02 had lost its install to a failed in-app
                update), refused when a per-user ShareGate.exe exists.
      - 1.7.0 - In-app update to 26.11.6 on SERVER01 was refused while
                PowerShell was open (CO-150-131) and then asked for UAC.
                Added -StopIdlePowerShell (samples PowerShell hosts per
                process and closes the idle ones; busy hosts with the
                ShareGate module block the server, busy hosts without it
                are left running; own console and its parents excluded),
                -RestartShareGate / -RestartShareGateFor /
                -RelaunchWaitSeconds (reopen ShareGate in the user's
                desktop session via a one-time Interactive scheduled task
                that hands ShareGate.exe to explorer.exe, verified, task
                removed), -ClearPendingSelfUpdate (removes waiting in-app
                update installers not newer than the installed version;
                waiting installers always reported). Stop step refuses a
                PID that is no longer ShareGate or PowerShell. New result
                columns: PowerShellHosts, PowerShellStopped,
                PowerShellLeftRunning, PendingSelfUpdates, PendingCleared,
                Relaunch. Removed Export-Csv -NoTypeInformation (no
                output change). #Requires moved below the help block so
                Get-Help finds the help again (it was hidden in 1.6.0).
      - 1.6.0 - Housekeeping no longer blocks idle servers: *.sdb app data
                writes are logged but not counted as busy, and the
                steady-timer verdict tolerates up to -SteadyWriteToleranceKB
                (default 256 KB) of writes. Ground truth: SERVER07 and SERVER10
                were confirmed idle by the operator but skipped by 1.5.0.
                Added -AssumeIdle for servers the operator has confirmed.
      - 1.5.0 - Busy detection judges I/O per process over two consecutive
                windows. Steady timer reads (same volume in both windows, no
                writes) count as idle. Evidence: svc05's ShareGate on SERVER01
                read exactly 29,352 KB per 30 s with 0 writes and no
                Microsoft 365 connections; SERVER09, SERVER04 and SERVER05 repeated
                identical volumes across days. Added
                -SteadyIoTolerancePercent and an IoDetail result column.
      - 1.4.0 - -TargetVersion Latest now also probes the download host for
                releases newer than the release notes (26.10.4 was
                downloadable on 2026-10-26 while the notes still listed
                26.10.3). Added -DocumentedOnly to keep the old behavior.
      - 1.3.1 - The server's local zone in the Started/Finished lines now
                shows its current name (for example Central Daylight Time
                while daylight saving applies) instead of the Windows zone
                ID, which always reads "Standard".
      - 1.3.0 - Run timing as proof of execution: every log line carries
                the UTC offset; start and finish are logged in server local
                time, UTC and -ReportTimeZone (default Eastern); elapsed
                time is logged even when the run fails; each result row has
                CheckedAt and CompletedAt ISO 8601 timestamps.
      - 1.2.0 - Busy detection retuned from SERVER03 evidence: an idle ShareGate
                rewrites userdata\cache\*.sdb about every 10 minutes, so a
                15-minute look-back flagged idle servers as busy. App data
                writes now count only during the sampling window
                (-RecentWriteMinutes default 0). Added a per-process I/O
                signal (-IdleIoKBThreshold, default 1024 KB) and an IoKB
                result column.
      - 1.1.1 - Fixed preflight failure 'value is not a valid value for the
                TargetVersion variable': the parsed MSI version reused the
                name of the new -TargetVersion parameter, whose
                ValidatePattern rejected the internal assignment. The parsed
                version now uses $TargetVersionObject.
      - 1.1.0 - Installer acquisition: -TargetVersion (default Latest, read
                from ShareGate's release notes) downloads ShareGate.<ver>.msi
                into -InstallerCacheDirectory; -MsiPath is now an optional
                override. Every MSI must have a Valid Authenticode signature
                from -ExpectedSigner and a ProductVersion matching the
                requested version.
      - 1.0.0 - Initial fleet upgrade: version gate from MSI properties,
                busy/idle detection, optional idle stop, hash-verified MSI
                push, msiexec exit-code handling, independent post-install
                verification, optional restart on 3010.
    Shell   : PowerShell 7.x (caller); remote blocks are Windows PowerShell 5.1 compatible.
    After   : Each account that uses ShareGate on an upgraded server should
              launch ShareGate once (GUI) before running ShareGate PowerShell
              commands, so the per-user app data upgrade can complete.
    Notes   : Run elevated when the local machine is a target that needs an
              upgrade. If the script or MSI is blocked after download, run
              Unblock-File on it.
#>
#Requires -Version 7.0
[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'ByName')]
param(
    [Parameter(Mandatory, ParameterSetName = 'ByName', ValueFromPipeline)]
    [ValidateNotNullOrEmpty()]
    [string[]]$ComputerName,

    [Parameter(Mandatory, ParameterSetName = 'ByFile')]
    [ValidateNotNullOrEmpty()]
    [string]$InputPath,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidatePattern('^(?i:latest)$|^\d+\.\d+\.\d+(\.\d+)?$')]
    [string]$TargetVersion = 'Latest',

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [switch]$DocumentedOnly,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateNotNullOrEmpty()]
    [string]$MsiPath,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateNotNullOrEmpty()]
    [string]$InstallerCacheDirectory = (Join-Path -Path $PSScriptRoot -ChildPath 'Installers'),

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateNotNullOrEmpty()]
    [string]$ExpectedSigner = 'Workleap Technologies Inc.',

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateNotNullOrEmpty()]
    [string]$AccountMapPath,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [System.Management.Automation.PSCredential]$Credential,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateSet('Kerberos', 'Negotiate')]
    [string]$Authentication = 'Kerberos',

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [switch]$StopIdleShareGate,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [switch]$StopIdlePowerShell,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [switch]$RestartShareGate,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateSet('StoppedOwners', 'AllLoggedOn')]
    [string]$RestartShareGateFor = 'StoppedOwners',

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateRange(10, 300)]
    [int]$RelaunchWaitSeconds = 90,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [switch]$ClearPendingSelfUpdate,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateNotNullOrEmpty()]
    [string[]]$PendingProfileFilter,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [switch]$InstallIfMissing,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [switch]$RestartIfRequired,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateRange(5, 300)]
    [int]$IdleSampleSeconds = 30,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateRange(0.1, 100)]
    [double]$IdleCpuPercentThreshold = 2,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateRange(0, 240)]
    [int]$RecentWriteMinutes = 0,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateRange(1, 1048576)]
    [int]$IdleIoKBThreshold = 1024,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateRange(0, 50)]
    [double]$SteadyIoTolerancePercent = 1,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateRange(1024, 10485760)]
    [int]$BusyIoKBPerWindow = 65536,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateRange(0, 102400)]
    [double]$SteadyWriteToleranceKB = 256,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateNotNullOrEmpty()]
    [string[]]$AssumeIdle,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateRange(5, 120)]
    [int]$InstallTimeoutMinutes = 30,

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

    $ScriptVersion = '1.7.2'
    $ScriptName = 'Update-ShareGateFleet'

    if ($Version.IsPresent) {
        Write-Output "$ScriptName v$ScriptVersion"
        return
    }

    $TargetNames = [System.Collections.Generic.List[string]]::new()
    $script:LogPath = $null
    $RemoteWorkFolder = 'C:\Windows\Temp\ShareGateUpgrade'
    $IncludePowerShellFlag = [bool]$StopIdlePowerShell.IsPresent
    $ReleaseNotesUri = 'https://help.sharegate.com/en/articles/13775949-sharegate-migrate-release-notes'
    $DownloadUriTemplate = 'https://assets.sharegate.com/sharegate/downloads/ShareGate.{0}.msi'

    # ------------------------------------------------------------------
    # Helpers (caller side)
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
            Add-Content -LiteralPath $script:LogPath -Value $Line -Encoding UTF8 -WhatIf:$false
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

    function Import-CredentialMap {
        [CmdletBinding()]
        [OutputType([hashtable])]
        param(
            [Parameter(Mandatory)]
            [string]$Path
        )

        if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
            throw "Account map not found: $Path"
        }

        [string]$ResolvedMapPath = (Resolve-Path -LiteralPath $Path).Path
        $MapFolder = Split-Path -Path $ResolvedMapPath -Parent
        $MapRows = @(Import-Csv -LiteralPath $ResolvedMapPath)

        if ($MapRows.Count -eq 0) {
            throw "Account map is empty: $ResolvedMapPath"
        }

        $MapColumns = @($MapRows[0].PSObject.Properties.Name)
        foreach ($RequiredColumn in @('ComputerName', 'CredentialPath')) {
            if ($MapColumns -notcontains $RequiredColumn) {
                throw "Account map must contain the columns ComputerName and CredentialPath: $ResolvedMapPath"
            }
        }

        $Map = @{}

        foreach ($MapRow in $MapRows) {
            $MapName = ([string]$MapRow.ComputerName).Trim()
            if (-not $MapName) {
                throw "Input-quality failure. Account map has a row with a blank ComputerName: $ResolvedMapPath"
            }

            $MapKey = ($MapName -split '\.')[0]
            if ($Map.ContainsKey($MapKey)) {
                throw "Input-quality failure. Account map lists '$MapKey' more than once: $ResolvedMapPath"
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

    function Get-MsiPropertySet {
        [CmdletBinding()]
        [OutputType([hashtable])]
        param(
            [Parameter(Mandatory)]
            [string]$Path,

            [Parameter(Mandatory)]
            [string[]]$PropertyName
        )

        $Result = @{}
        $Installer = $null
        $Database = $null

        try {
            $Installer = New-Object -ComObject WindowsInstaller.Installer
            $Database = $Installer.GetType().InvokeMember('OpenDatabase', 'InvokeMethod', $null, $Installer, @($Path, 0))

            foreach ($Name in $PropertyName) {
                $View = $null
                try {
                    $Query = "SELECT Value FROM Property WHERE Property = '$Name'"
                    $View = $Database.GetType().InvokeMember('OpenView', 'InvokeMethod', $null, $Database, @($Query))
                    $null = $View.GetType().InvokeMember('Execute', 'InvokeMethod', $null, $View, $null)
                    $Record = $View.GetType().InvokeMember('Fetch', 'InvokeMethod', $null, $View, $null)

                    if ($null -ne $Record) {
                        $Result[$Name] = [string]$Record.GetType().InvokeMember('StringData', 'GetProperty', $null, $Record, @(1))
                        $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($Record)
                    }

                    $null = $View.GetType().InvokeMember('Close', 'InvokeMethod', $null, $View, $null)
                }
                finally {
                    if ($null -ne $View) {
                        $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($View)
                    }
                }
            }
        }
        finally {
            if ($null -ne $Database) {
                $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($Database)
            }
            if ($null -ne $Installer) {
                $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($Installer)
            }
            [System.GC]::Collect()
            [System.GC]::WaitForPendingFinalizers()
        }

        return $Result
    }

    function Get-LatestShareGateVersion {
        [CmdletBinding()]
        [OutputType([string])]
        param(
            [Parameter(Mandatory)]
            [string]$Uri
        )

        try {
            $Page = Invoke-WebRequest -Uri $Uri -TimeoutSec 60 -ErrorAction Stop
        }
        catch {
            throw "Could not read the ShareGate release notes ($Uri): $($_.Exception.Message). Use -TargetVersion <x.y.z> or -MsiPath instead."
        }

        $VersionMatches = [regex]::Matches([string]$Page.Content, '(?i)ShareGate Migrate (\d+\.\d+\.\d+(?:\.\d+)?)')
        $Candidates = [System.Collections.Generic.List[object]]::new()

        foreach ($VersionMatch in $VersionMatches) {
            $Parsed = $null
            if ([version]::TryParse($VersionMatch.Groups[1].Value, [ref]$Parsed)) {
                $Candidates.Add([pscustomobject]@{ Text = $VersionMatch.Groups[1].Value; Parsed = $Parsed })
            }
        }

        if ($Candidates.Count -eq 0) {
            throw "No ShareGate Migrate version found on the release notes page ($Uri). The page layout may have changed. Use -TargetVersion <x.y.z> or -MsiPath instead."
        }

        $Newest = $Candidates | Sort-Object -Property Parsed -Descending | Select-Object -First 1
        return [string]$Newest.Text
    }

    function Test-InstallerPublished {
        [CmdletBinding()]
        [OutputType([bool])]
        param(
            [Parameter(Mandatory)]
            [string]$Uri
        )

        # True: file exists. False: 403/404 (not published). Throws on any
        # other failure so the caller can stop probing instead of guessing.
        try {
            $null = Invoke-WebRequest -Uri $Uri -Method Head -TimeoutSec 30 -ErrorAction Stop
            return $true
        }
        catch {
            $StatusCode = 0
            $ResponseProperty = $_.Exception.PSObject.Properties['Response']
            if ($null -ne $ResponseProperty -and $null -ne $ResponseProperty.Value) {
                $StatusCode = [int]$ResponseProperty.Value.StatusCode
            }

            if ($StatusCode -in @(403, 404)) {
                return $false
            }

            throw "Probe of $Uri failed: $($_.Exception.Message)"
        }
    }

    function Find-NewerShareGateRelease {
        [CmdletBinding()]
        [OutputType([string])]
        param(
            [Parameter(Mandatory)]
            [string]$StartVersionText,

            [Parameter(Mandatory)]
            [string]$UriTemplate
        )

        # ShareGate numbers releases YY.M.patch with consecutive patch numbers
        # (26.9.1 .. 26.9.5, 26.10.1 ..). Walk forward one release at a time:
        # next patch in the same series, otherwise the first patch of the
        # next month's series. Stop at the first gap.
        $Current = [version]$StartVersionText
        $ProbeCount = 0

        while ($ProbeCount -lt 20) {
            $Candidates = @(
                '{0}.{1}.{2}' -f $Current.Major, $Current.Minor, ($Current.Build + 1)
            )
            if ($Current.Minor -ge 12) {
                $Candidates += '{0}.1.1' -f ($Current.Major + 1)
            }
            else {
                $Candidates += '{0}.{1}.1' -f $Current.Major, ($Current.Minor + 1)
            }

            $Found = $null
            foreach ($Candidate in $Candidates) {
                $ProbeCount++
                if (Test-InstallerPublished -Uri ($UriTemplate -f $Candidate)) {
                    $Found = $Candidate
                    break
                }
            }

            if ($null -eq $Found) {
                break
            }

            $Current = [version]$Found
        }

        return ('{0}.{1}.{2}' -f $Current.Major, $Current.Minor, $Current.Build)
    }

    function Test-InstallerSignature {
        [CmdletBinding()]
        param(
            [Parameter(Mandatory)]
            [string]$Path,

            [Parameter(Mandatory)]
            [string]$Signer
        )

        $SignatureInfo = Get-AuthenticodeSignature -LiteralPath $Path
        $SignerName = ''
        $Thumbprint = ''

        if ($null -ne $SignatureInfo.SignerCertificate) {
            $SignerName = $SignatureInfo.SignerCertificate.GetNameInfo([System.Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $false)
            $Thumbprint = $SignatureInfo.SignerCertificate.Thumbprint
        }

        $Reason = ''
        if ($SignatureInfo.Status -ne [System.Management.Automation.SignatureStatus]::Valid) {
            $Reason = "Signature status is $($SignatureInfo.Status) ($($SignatureInfo.StatusMessage))."
        }
        elseif ($SignerName -ne $Signer) {
            $Reason = "Signer is '$SignerName', expected '$Signer'."
        }

        [pscustomobject]@{
            IsTrusted  = (-not $Reason)
            Status     = [string]$SignatureInfo.Status
            Signer     = $SignerName
            Thumbprint = $Thumbprint
            Reason     = $Reason
        }
    }

    function Get-ShareGateInstaller {
        [CmdletBinding()]
        [OutputType([string])]
        param(
            [Parameter(Mandatory)]
            [string]$VersionText,

            [Parameter(Mandatory)]
            [string]$CacheDirectory,

            [Parameter(Mandatory)]
            [string]$UriTemplate,

            [Parameter(Mandatory)]
            [string]$Signer
        )

        if (-not (Test-Path -LiteralPath $CacheDirectory -PathType Container)) {
            $null = New-Item -Path $CacheDirectory -ItemType Directory -Force
        }

        $FileName = 'ShareGate.{0}.msi' -f $VersionText
        $CachedPath = Join-Path -Path $CacheDirectory -ChildPath $FileName

        if (Test-Path -LiteralPath $CachedPath -PathType Leaf) {
            $CachedSignature = Test-InstallerSignature -Path $CachedPath -Signer $Signer
            if ($CachedSignature.IsTrusted) {
                Write-ScriptLog -Message "Using cached installer $CachedPath (signer $($CachedSignature.Signer), thumbprint $($CachedSignature.Thumbprint))." -Level INFO
                return $CachedPath
            }

            Write-ScriptLog -Message "Cached installer $CachedPath failed signature verification ($($CachedSignature.Reason)); downloading a fresh copy." -Level WARN
        }

        $DownloadUri = $UriTemplate -f $VersionText
        $PartialPath = "$CachedPath.partial"

        Write-ScriptLog -Message "Downloading $DownloadUri ..." -Level INFO

        try {
            Invoke-WebRequest -Uri $DownloadUri -OutFile $PartialPath -TimeoutSec 900 -ErrorAction Stop
        }
        catch {
            if (Test-Path -LiteralPath $PartialPath) {
                Remove-Item -LiteralPath $PartialPath -Force
            }
            throw "Download failed for $DownloadUri : $($_.Exception.Message). Check the version number, or use -MsiPath."
        }

        $DownloadSignature = Test-InstallerSignature -Path $PartialPath -Signer $Signer
        if (-not $DownloadSignature.IsTrusted) {
            Remove-Item -LiteralPath $PartialPath -Force
            throw "Safety check failed for downloaded $FileName : $($DownloadSignature.Reason) The file was deleted."
        }

        Move-Item -LiteralPath $PartialPath -Destination $CachedPath -Force
        Write-ScriptLog -Message "Downloaded and verified $CachedPath (signer $($DownloadSignature.Signer), thumbprint $($DownloadSignature.Thumbprint))." -Level SUCCESS

        return $CachedPath
    }

    function Invoke-TargetBlock {
        [CmdletBinding()]
        param(
            [AllowNull()]
            [System.Management.Automation.Runspaces.PSSession]$Session,

            [Parameter(Mandatory)]
            [scriptblock]$ScriptBlock,

            [object[]]$ArgumentList = @()
        )

        if ($null -eq $Session) {
            return (& $ScriptBlock @ArgumentList)
        }

        return (Invoke-Command -Session $Session -ScriptBlock $ScriptBlock -ArgumentList $ArgumentList -ErrorAction Stop)
    }

    # ------------------------------------------------------------------
    # Target-side blocks (Windows PowerShell 5.1 compatible).
    # Each returns ONE flat object so remoting serialization is lossless.
    # ------------------------------------------------------------------
    $GetStateBlock = {
        param(
            [int]$SampleSeconds,
            [int]$WriteWindowMinutes,
            [bool]$IncludePowerShell
        )

        Set-StrictMode -Version Latest
        $ErrorActionPreference = 'Stop'
        $WhatIfPreference = $false

        function Get-TargetSafeValue {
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

        $Notes = New-Object -TypeName System.Collections.Generic.List[string]

        $CurrentIdentity = [System.Security.Principal.WindowsIdentity]::GetCurrent()
        $Principal = New-Object -TypeName System.Security.Principal.WindowsPrincipal -ArgumentList $CurrentIdentity
        $IsElevated = $Principal.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)

        # --- Installed ShareGate Migrate (machine scope) ---
        $InstalledVersions = New-Object -TypeName System.Collections.Generic.List[string]
        $InstallLocation = ''

        foreach ($UninstallPath in @(
                'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
                'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall'
            )) {
            if (-not (Test-Path -LiteralPath $UninstallPath)) {
                continue
            }

            foreach ($Key in @(Get-ChildItem -LiteralPath $UninstallPath -ErrorAction SilentlyContinue)) {
                $Properties = $null
                try {
                    $Properties = Get-ItemProperty -LiteralPath $Key.PSPath -ErrorAction Stop
                }
                catch {
                    continue
                }

                if ([string](Get-TargetSafeValue -InputObject $Properties -Name 'DisplayName') -ne 'ShareGate Migrate') {
                    continue
                }

                $InstalledVersions.Add([string](Get-TargetSafeValue -InputObject $Properties -Name 'DisplayVersion'))

                $Location = [string](Get-TargetSafeValue -InputObject $Properties -Name 'InstallLocation')
                if ($Location) {
                    $InstallLocation = $Location
                }
            }
        }

        $ExeVersion = ''
        if ($InstallLocation) {
            $ExePath = Join-Path -Path $InstallLocation -ChildPath 'ShareGate.exe'
            if (Test-Path -LiteralPath $ExePath -PathType Leaf) {
                $ExeVersion = [string](Get-Item -LiteralPath $ExePath).VersionInfo.ProductVersion
            }
        }

        # --- Per-user ShareGate copies (only looked for when no machine-wide
        # install is registered; an all-users install over a per-user one
        # is a known failure case) ---
        $PerUserExeParts = New-Object -TypeName System.Collections.Generic.List[string]
        if ($InstalledVersions.Count -eq 0) {
            try {
                foreach ($ScanProfile in @(Get-CimInstance -ClassName Win32_UserProfile -ErrorAction Stop | Where-Object { -not $_.Special })) {
                    $ScanRoot = Join-Path -Path ([string]$ScanProfile.LocalPath) -ChildPath 'AppData\Local'
                    if (-not (Test-Path -LiteralPath $ScanRoot -PathType Container)) {
                        continue
                    }
                    foreach ($FoundExe in @(Get-ChildItem -LiteralPath $ScanRoot -Filter 'ShareGate.exe' -File -Recurse -Depth 3 -ErrorAction SilentlyContinue | Select-Object -First 3)) {
                        $PerUserExeParts.Add($FoundExe.FullName)
                    }
                }
            }
            catch {
                $Notes.Add("Per-user ShareGate scan failed: $($_.Exception.Message)")
            }
        }

        # --- ShareGate processes ---
        $ShareGateProcesses = @()
        if ($IsElevated) {
            $ShareGateProcesses = @(Get-Process -Name 'ShareGate*' -IncludeUserName -ErrorAction SilentlyContinue)
        }
        else {
            $ShareGateProcesses = @(Get-Process -Name 'ShareGate*' -ErrorAction SilentlyContinue)
            $Notes.Add('Not elevated: process owners cannot be read.')
        }

        $ProcessIds = @($ShareGateProcesses | ForEach-Object { [int]$_.Id })
        $ProcessOwners = @(
            $ShareGateProcesses |
                ForEach-Object { [string](Get-TargetSafeValue -InputObject $_ -Name 'UserName') } |
                Where-Object { $_ } |
                Sort-Object -Unique
        )
        $ShareGateOwnerList = @($ProcessOwners)
        $ProcessSummary = (@($ShareGateProcesses | ForEach-Object {
                    '{0} PID {1} {2}' -f $_.ProcessName, $_.Id, [string](Get-TargetSafeValue -InputObject $_ -Name 'UserName')
                }) -join '; ')

        # --- PowerShell hosts ---
        # The process running this block and its ancestors are never
        # listed (on a local target that is the caller's own console).
        $ExcludedIds = New-Object -TypeName System.Collections.Generic.List[int]
        $ExcludedIds.Add([int]$PID)
        try {
            $ParentMap = @{}
            foreach ($ProcessRow in @(Get-CimInstance -ClassName Win32_Process -ErrorAction Stop)) {
                $ParentMap[[int]$ProcessRow.ProcessId] = [int]$ProcessRow.ParentProcessId
            }
            $WalkId = [int]$PID
            for ($Depth = 0; $Depth -lt 16; $Depth++) {
                if (-not $ParentMap.ContainsKey($WalkId)) {
                    break
                }
                $WalkId = $ParentMap[$WalkId]
                if ($WalkId -le 4 -or $ExcludedIds.Contains($WalkId)) {
                    break
                }
                $ExcludedIds.Add($WalkId)
            }
        }
        catch {
            $Notes.Add("Process tree unreadable: $($_.Exception.Message)")
        }

        $ModuleHostCount = 0
        $UninspectableHostCount = 0
        $PowerShellIdList = New-Object -TypeName System.Collections.Generic.List[int]
        $ModuleHostIdList = New-Object -TypeName System.Collections.Generic.List[int]
        $PowerShellParts = New-Object -TypeName System.Collections.Generic.List[string]
        $PowerShellProcesses = @()

        if ($IsElevated) {
            $AllHosts = @(Get-Process -Name 'powershell', 'pwsh', 'powershell_ise' -IncludeUserName -ErrorAction SilentlyContinue)
        }
        else {
            $AllHosts = @(Get-Process -Name 'powershell', 'pwsh', 'powershell_ise' -ErrorAction SilentlyContinue)
        }

        foreach ($HostProcess in $AllHosts) {
            if ($ExcludedIds.Contains([int]$HostProcess.Id)) {
                continue
            }

            $HostOwner = [string](Get-TargetSafeValue -InputObject $HostProcess -Name 'UserName')
            $HasModule = $false

            try {
                $LoadedModules = @($HostProcess.Modules | Where-Object { $_.ModuleName -like 'Sharegate*' })
                if ($LoadedModules.Count -gt 0) {
                    $HasModule = $true
                    $ModuleHostCount++
                    $ModuleHostIdList.Add([int]$HostProcess.Id)
                    $Notes.Add("PowerShell PID $($HostProcess.Id) has a ShareGate module loaded.")
                }
            }
            catch {
                $UninspectableHostCount++
                $Notes.Add("PowerShell PID $($HostProcess.Id) could not be inspected.")
            }

            $PowerShellIdList.Add([int]$HostProcess.Id)
            $PowerShellProcesses += $HostProcess
            $ModuleLabel = if ($HasModule) { ' [ShareGate module]' } else { '' }
            $PowerShellParts.Add(('{0} PID {1} {2}{3}' -f $HostProcess.ProcessName, $HostProcess.Id, $HostOwner, $ModuleLabel))
        }

        # --- ShareGate in-app updates waiting in user profiles ---
        $PendingUpdateParts = New-Object -TypeName System.Collections.Generic.List[string]
        try {
            foreach ($UserProfile in @(Get-CimInstance -ClassName Win32_UserProfile -ErrorAction Stop | Where-Object { -not $_.Special })) {
                $PendingPath = Join-Path -Path ([string]$UserProfile.LocalPath) -ChildPath 'AppData\Local\Sharegate\PendingUpdates'
                if (-not (Test-Path -LiteralPath $PendingPath -PathType Container)) {
                    continue
                }
                foreach ($PendingFile in @(Get-ChildItem -LiteralPath $PendingPath -Filter 'ShareGate.*.msi' -File -ErrorAction SilentlyContinue)) {
                    $PendingUpdateParts.Add(('{0}\{1}' -f (Split-Path -Path ([string]$UserProfile.LocalPath) -Leaf), $PendingFile.Name))
                }
            }
        }
        catch {
            $Notes.Add("Pending update check failed: $($_.Exception.Message)")
        }

        # --- Activity sampling (only when requested and ShareGate is running) ---
        # Two consecutive windows of $SampleSeconds each, measured per process.
        # Comparing the windows separates real work (varying I/O, writes)
        # from an open ShareGate re-reading the same data on a timer
        # (identical read volume in both windows, no writes).
        $Sampled = $false
        $MaxCpuPercent = 0.0
        $IoKB = 0.0
        $RecentWriteCount = 0
        $StoreWriteCount = 0
        $UnresolvedOwnerCount = 0
        $SampledIdList = New-Object -TypeName System.Collections.Generic.List[int]
        $IoWindow1List = New-Object -TypeName System.Collections.Generic.List[double]
        $IoWindow2List = New-Object -TypeName System.Collections.Generic.List[double]
        $WriteKBList = New-Object -TypeName System.Collections.Generic.List[double]
        $CpuByIdList = New-Object -TypeName System.Collections.Generic.List[double]
        $KindList = New-Object -TypeName System.Collections.Generic.List[string]

        # Processes to sample: ShareGate always; PowerShell hosts only when
        # the caller may stop them. ShareGate copies run inside the
        # PowerShell host that loaded the module, so a host's own CPU and
        # I/O show whether it is copying.
        $SampleProcesses = @($ShareGateProcesses)
        if ($IncludePowerShell) {
            $SampleProcesses += @($PowerShellProcesses)
        }

        # App data owners: ShareGate process owners plus owners of hosts
        # with the ShareGate module loaded.
        if ($IncludePowerShell -and $ModuleHostIdList.Count -gt 0) {
            $ModuleOwners = @(
                $PowerShellProcesses |
                    Where-Object { $ModuleHostIdList.Contains([int]$_.Id) } |
                    ForEach-Object { [string](Get-TargetSafeValue -InputObject $_ -Name 'UserName') } |
                    Where-Object { $_ }
            )
            $ProcessOwners = @(@($ProcessOwners) + $ModuleOwners | Sort-Object -Unique)
        }

        if ($SampleSeconds -gt 0 -and $SampleProcesses.Count -gt 0) {
            $Sampled = $true
            $CpuBefore = @{}
            $IoFilter = (@($SampleProcesses | ForEach-Object { 'ProcessId = {0}' -f $_.Id }) -join ' OR ')

            $GetIoSnapshot = {
                $Snapshot = @{}
                foreach ($ProcessInfo in @(Get-CimInstance -ClassName Win32_Process -Filter $IoFilter -ErrorAction Stop)) {
                    $Snapshot[[int]$ProcessInfo.ProcessId] = [pscustomobject]@{
                        Total = [double]$ProcessInfo.ReadTransferCount + [double]$ProcessInfo.WriteTransferCount + [double]$ProcessInfo.OtherTransferCount
                        Write = [double]$ProcessInfo.WriteTransferCount
                    }
                }
                $Snapshot
            }

            foreach ($ShareGateProcess in $SampleProcesses) {
                try {
                    $CpuBefore[[int]$ShareGateProcess.Id] = $ShareGateProcess.TotalProcessorTime.TotalMilliseconds
                }
                catch {
                    $UnresolvedOwnerCount++
                    $Notes.Add("CPU time unreadable for PID $($ShareGateProcess.Id).")
                }
            }

            $Snapshot0 = $null
            $Snapshot1 = $null
            $Snapshot2 = $null
            $SampleStart = Get-Date

            try {
                $Snapshot0 = & $GetIoSnapshot
                Start-Sleep -Seconds $SampleSeconds
                $Snapshot1 = & $GetIoSnapshot
                Start-Sleep -Seconds $SampleSeconds
                $Snapshot2 = & $GetIoSnapshot
            }
            catch {
                $UnresolvedOwnerCount++
                $Notes.Add("I/O counters unreadable: $($_.Exception.Message)")
            }

            if ($null -ne $Snapshot0 -and $null -ne $Snapshot1 -and $null -ne $Snapshot2) {
                foreach ($SnapshotId in @($Snapshot0.Keys)) {
                    if (-not ($Snapshot1.ContainsKey($SnapshotId) -and $Snapshot2.ContainsKey($SnapshotId))) {
                        continue
                    }

                    $Window1KB = [math]::Round(($Snapshot1[$SnapshotId].Total - $Snapshot0[$SnapshotId].Total) / 1KB, 1)
                    $Window2KB = [math]::Round(($Snapshot2[$SnapshotId].Total - $Snapshot1[$SnapshotId].Total) / 1KB, 1)
                    $WrittenKB = [math]::Round(($Snapshot2[$SnapshotId].Write - $Snapshot0[$SnapshotId].Write) / 1KB, 1)

                    $SampledIdList.Add([int]$SnapshotId)
                    $IoWindow1List.Add($Window1KB)
                    $IoWindow2List.Add($Window2KB)
                    $WriteKBList.Add($WrittenKB)
                    $IoKB += $Window1KB
                }
                $IoKB = [math]::Round($IoKB, 1)
            }

            $ShareGateIdSet = @($ShareGateProcesses | ForEach-Object { [int]$_.Id })
            $CpuById = @{}
            foreach ($SampledId in @($CpuBefore.Keys)) {
                $Current = Get-Process -Id $SampledId -ErrorAction SilentlyContinue
                if ($null -eq $Current) {
                    continue
                }

                $DeltaMs = $Current.TotalProcessorTime.TotalMilliseconds - $CpuBefore[$SampledId]
                $CpuPercent = [math]::Round(($DeltaMs / (2 * $SampleSeconds * 1000 * [Environment]::ProcessorCount)) * 100, 2)
                $CpuById[[int]$SampledId] = $CpuPercent

                # Plain PowerShell hosts (no ShareGate module) never make
                # ShareGate busy; their CPU is judged per process by the caller.
                $CountsForShareGate = ($ShareGateIdSet -contains [int]$SampledId) -or $ModuleHostIdList.Contains([int]$SampledId)
                if ($CountsForShareGate -and $CpuPercent -gt $MaxCpuPercent) {
                    $MaxCpuPercent = $CpuPercent
                }
            }

            foreach ($SampledId in $SampledIdList) {
                $CpuValue = if ($CpuById.ContainsKey([int]$SampledId)) { [double]$CpuById[[int]$SampledId] } else { [double]0 }
                $CpuByIdList.Add($CpuValue)

                if ($ShareGateIdSet -contains [int]$SampledId) {
                    $KindList.Add('ShareGate')
                }
                elseif ($ModuleHostIdList.Contains([int]$SampledId)) {
                    $KindList.Add('PowerShellModule')
                }
                else {
                    $KindList.Add('PowerShell')
                }
            }

            # Recent writes in each owner's ShareGate app data.
            $Profiles = @()
            try {
                $Profiles = @(Get-CimInstance -ClassName Win32_UserProfile -ErrorAction Stop | Where-Object { -not $_.Special })
            }
            catch {
                $Notes.Add("Win32_UserProfile query failed: $($_.Exception.Message)")
            }

            if ($ProcessOwners.Count -eq 0) {
                $UnresolvedOwnerCount++
                $Notes.Add('ShareGate process owners unknown; app data activity not checked.')
            }

            # Writes are counted from the start of the sample window, or
            # further back when a look-back window is requested.
            if ($WriteWindowMinutes -gt 0) {
                $Cutoff = (Get-Date).AddMinutes(-$WriteWindowMinutes)
                $WindowText = "last $WriteWindowMinutes min"
            }
            else {
                $Cutoff = $SampleStart
                $WindowText = "the $(2 * $SampleSeconds)s sample"
            }

            foreach ($Owner in $ProcessOwners) {
                $OwnerSid = $null
                try {
                    $Account = New-Object -TypeName System.Security.Principal.NTAccount -ArgumentList $Owner
                    $OwnerSid = $Account.Translate([System.Security.Principal.SecurityIdentifier]).Value
                }
                catch {
                    $UnresolvedOwnerCount++
                    $Notes.Add("Could not resolve SID for $Owner.")
                    continue
                }

                $OwnerProfile = @($Profiles | Where-Object { $_.SID -eq $OwnerSid }) | Select-Object -First 1
                if ($null -eq $OwnerProfile) {
                    $UnresolvedOwnerCount++
                    $Notes.Add("No profile found for $Owner.")
                    continue
                }

                $DataPath = Join-Path -Path ([string]$OwnerProfile.LocalPath) -ChildPath 'AppData\Local\Sharegate'
                if (-not (Test-Path -LiteralPath $DataPath)) {
                    continue
                }

                $RecentFiles = @(
                    Get-ChildItem -LiteralPath $DataPath -File -Recurse -Force -ErrorAction SilentlyContinue |
                        Where-Object { $_.LastWriteTime -gt $Cutoff }
                )

                # ShareGate's internal store files (*.sdb) are rewritten by an
                # idle ShareGate (cache/core housekeeping), so they are counted
                # separately and are not evidence of a copy on their own.
                $StoreFiles = @($RecentFiles | Where-Object { $_.Extension -eq '.sdb' })
                $OtherFiles = @($RecentFiles | Where-Object { $_.Extension -ne '.sdb' })
                $StoreWriteCount += $StoreFiles.Count

                if ($OtherFiles.Count -gt 0) {
                    $RecentWriteCount += $OtherFiles.Count
                    $Newest = $OtherFiles | Sort-Object -Property LastWriteTime -Descending | Select-Object -First 1
                    $Notes.Add("$Owner app data: $($OtherFiles.Count) non-store file(s) written during $WindowText (newest $($Newest.Name) at $($Newest.LastWriteTime.ToString('HH:mm:ss'))).")
                }

                if ($StoreFiles.Count -gt 0) {
                    $NewestStore = $StoreFiles | Sort-Object -Property LastWriteTime -Descending | Select-Object -First 1
                    $Notes.Add("$Owner app data: $($StoreFiles.Count) store (.sdb) file(s) written during $WindowText (newest $($NewestStore.Name)); housekeeping, not counted as busy.")
                }
            }
        }

        [pscustomobject]@{
            ComputerName           = $env:COMPUTERNAME
            IsElevated             = [bool]$IsElevated
            ExecutionIdentity      = [string]$CurrentIdentity.Name
            InstalledVersions      = ($InstalledVersions.ToArray() -join '; ')
            InstalledCount         = $InstalledVersions.Count
            InstallLocation        = $InstallLocation
            ExeVersion             = $ExeVersion
            PerUserExes            = ($PerUserExeParts.ToArray() -join '; ')
            ProcessIds             = [int[]]$ProcessIds
            ProcessSummary         = $ProcessSummary
            ShareGateOwners        = [string[]]$ShareGateOwnerList
            ModuleHostCount        = $ModuleHostCount
            UninspectableHostCount = $UninspectableHostCount
            Sampled                = $Sampled
            MaxCpuPercent          = [double]$MaxCpuPercent
            IoKB                   = [double]$IoKB
            SampledIds             = [int[]]$SampledIdList.ToArray()
            IoWindow1KB            = [double[]]$IoWindow1List.ToArray()
            IoWindow2KB            = [double[]]$IoWindow2List.ToArray()
            WriteKB                = [double[]]$WriteKBList.ToArray()
            SampledCpu             = [double[]]$CpuByIdList.ToArray()
            SampledKinds           = [string[]]$KindList.ToArray()
            PowerShellIds          = [int[]]$PowerShellIdList.ToArray()
            ModuleHostIds          = [int[]]$ModuleHostIdList.ToArray()
            PowerShellSummary      = ($PowerShellParts.ToArray() -join '; ')
            PendingUpdates         = ($PendingUpdateParts.ToArray() -join '; ')
            RecentWriteCount       = $RecentWriteCount
            StoreWriteCount        = $StoreWriteCount
            UnresolvedOwnerCount   = $UnresolvedOwnerCount
            Notes                  = ($Notes.ToArray() -join ' | ')
        }
    }

    $StopProcessBlock = {
        param(
            [int[]]$ProcessIdList
        )

        Set-StrictMode -Version Latest
        $ErrorActionPreference = 'Stop'

        $StopErrors = New-Object -TypeName System.Collections.Generic.List[string]
        $SkippedIds = New-Object -TypeName System.Collections.Generic.List[int]

        foreach ($TargetId in $ProcessIdList) {
            # Guard against PID reuse: only ShareGate and PowerShell
            # processes are ever stopped.
            $Candidate = Get-Process -Id $TargetId -ErrorAction SilentlyContinue
            if ($null -eq $Candidate) {
                continue
            }
            if (-not ($Candidate.ProcessName -like 'ShareGate*' -or @('powershell', 'pwsh', 'powershell_ise') -contains $Candidate.ProcessName)) {
                $SkippedIds.Add([int]$TargetId)
                $StopErrors.Add("PID $TargetId is now $($Candidate.ProcessName); not stopped.")
                continue
            }

            try {
                Stop-Process -Id $TargetId -Force -ErrorAction Stop
            }
            catch {
                if (Get-Process -Id $TargetId -ErrorAction SilentlyContinue) {
                    $StopErrors.Add("PID $TargetId : $($_.Exception.Message)")
                }
            }
        }

        Start-Sleep -Seconds 5
        $Remaining = @(Get-Process -Name 'ShareGate*' -ErrorAction SilentlyContinue)
        $RemainingRequested = @(
            $ProcessIdList |
                Where-Object { -not $SkippedIds.Contains([int]$_) } |
                Where-Object { $null -ne (Get-Process -Id $_ -ErrorAction SilentlyContinue) }
        )

        [pscustomobject]@{
            RemainingCount          = $Remaining.Count
            RemainingIds            = (@($Remaining | ForEach-Object { $_.Id }) -join ', ')
            RemainingRequestedCount = $RemainingRequested.Count
            RemainingRequestedIds   = ($RemainingRequested -join ', ')
            Errors                  = ($StopErrors.ToArray() -join ' | ')
        }
    }

    $PrepareFolderBlock = {
        param(
            [string]$FolderPath
        )

        Set-StrictMode -Version Latest
        $ErrorActionPreference = 'Stop'

        if (-not (Test-Path -LiteralPath $FolderPath -PathType Container)) {
            $null = New-Item -Path $FolderPath -ItemType Directory -Force
        }

        [pscustomobject]@{
            Exists = (Test-Path -LiteralPath $FolderPath -PathType Container)
        }
    }

    $GetHashBlock = {
        param(
            [string]$FilePath
        )

        Set-StrictMode -Version Latest
        $ErrorActionPreference = 'Stop'
        $WhatIfPreference = $false

        $Hash = ''
        if (Test-Path -LiteralPath $FilePath -PathType Leaf) {
            $Hash = [string](Get-FileHash -LiteralPath $FilePath -Algorithm SHA256).Hash
        }

        [pscustomobject]@{
            Hash = $Hash
        }
    }

    $InstallBlock = {
        param(
            [string]$PackagePath,
            [string]$InstallLogPath,
            [int]$TimeoutMinutes
        )

        Set-StrictMode -Version Latest
        $ErrorActionPreference = 'Stop'

        $MsiExecPath = Join-Path -Path $env:SystemRoot -ChildPath 'System32\msiexec.exe'
        $MsiArguments = '/i "{0}" /qn /norestart SHAREGATEINSTALLSCOPE=PERMACHINE RESTARTEDASADMIN=1 ALLUSERS=1 /l*v "{1}"' -f $PackagePath, $InstallLogPath

        $InstallerProcess = Start-Process -FilePath $MsiExecPath -ArgumentList $MsiArguments -PassThru
        $null = $InstallerProcess.Handle

        $Exited = $InstallerProcess.WaitForExit($TimeoutMinutes * 60 * 1000)

        if (-not $Exited) {
            return [pscustomobject]@{
                ExitCode  = -1
                TimedOut  = $true
                ProcessId = $InstallerProcess.Id
                Arguments = $MsiArguments
            }
        }

        $InstallerProcess.WaitForExit()

        [pscustomobject]@{
            ExitCode  = [int]$InstallerProcess.ExitCode
            TimedOut  = $false
            ProcessId = $InstallerProcess.Id
            Arguments = $MsiArguments
        }
    }

    $RemoveFileBlock = {
        param(
            [string]$FilePath
        )

        Set-StrictMode -Version Latest
        $ErrorActionPreference = 'Stop'

        if (Test-Path -LiteralPath $FilePath -PathType Leaf) {
            Remove-Item -LiteralPath $FilePath -Force
        }

        [pscustomobject]@{
            Removed = -not (Test-Path -LiteralPath $FilePath -PathType Leaf)
        }
    }

    $RestartBlock = {
        param(
            [int]$DelaySeconds,
            [string]$Comment
        )

        $ShutdownPath = Join-Path -Path $env:SystemRoot -ChildPath 'System32\shutdown.exe'
        & $ShutdownPath /r /t $DelaySeconds /d p:4:1 /c $Comment
        $ShutdownExitCode = $LASTEXITCODE

        [pscustomobject]@{
            ExitCode = [int]$ShutdownExitCode
        }
    }

    # Removes ShareGate in-app update installers that are not newer than
    # the version now installed, so the in-app updater does not offer the
    # same update again (with its UAC prompt) when ShareGate next opens.
    $ClearPendingBlock = {
        param(
            [string]$InstalledVersionText,
            [string[]]$ProfileFilter
        )

        Set-StrictMode -Version Latest
        $ErrorActionPreference = 'Stop'

        $Removed = New-Object -TypeName System.Collections.Generic.List[string]
        $Kept = New-Object -TypeName System.Collections.Generic.List[string]
        $Errors = New-Object -TypeName System.Collections.Generic.List[string]
        $InstalledVersion = [version]$InstalledVersionText

        foreach ($UserProfile in @(Get-CimInstance -ClassName Win32_UserProfile -ErrorAction Stop | Where-Object { -not $_.Special })) {
            $ProfileLeaf = Split-Path -Path ([string]$UserProfile.LocalPath) -Leaf
            $PendingPath = Join-Path -Path ([string]$UserProfile.LocalPath) -ChildPath 'AppData\Local\Sharegate\PendingUpdates'
            if (-not (Test-Path -LiteralPath $PendingPath -PathType Container)) {
                continue
            }

            $ProfileAllowed = $false
            foreach ($FilterPattern in @($ProfileFilter)) {
                if ($ProfileLeaf -like $FilterPattern) {
                    $ProfileAllowed = $true
                }
            }
            if (-not $ProfileAllowed) {
                $Kept.Add("$ProfileLeaf\* (profile not in -PendingProfileFilter)")
                continue
            }

            foreach ($PendingFile in @(Get-ChildItem -LiteralPath $PendingPath -Filter 'ShareGate.*.msi' -File -ErrorAction SilentlyContinue)) {
                $Label = '{0}\{1}' -f $ProfileLeaf, $PendingFile.Name
                $VersionMatch = [regex]::Match($PendingFile.Name, '^ShareGate\.(\d+(\.\d+){1,3})\.msi$', 'IgnoreCase')
                if (-not $VersionMatch.Success) {
                    $Kept.Add("$Label (version not in name)")
                    continue
                }

                $PendingVersion = [version]$VersionMatch.Groups[1].Value
                $PendingNormalized = New-Object -TypeName System.Version -ArgumentList $PendingVersion.Major, $PendingVersion.Minor, ([math]::Max($PendingVersion.Build, 0)), ([math]::Max($PendingVersion.Revision, 0))
                if ($PendingNormalized -gt $InstalledVersion) {
                    $Kept.Add("$Label (newer than installed)")
                    continue
                }

                try {
                    Remove-Item -LiteralPath $PendingFile.FullName -Force -ErrorAction Stop
                    $Removed.Add($Label)
                }
                catch {
                    $Errors.Add("$Label : $($_.Exception.Message)")
                }
            }
        }

        [pscustomobject]@{
            Removed = ($Removed.ToArray() -join '; ')
            Kept    = ($Kept.ToArray() -join '; ')
            Errors  = ($Errors.ToArray() -join ' | ')
        }
    }

    # Starts ShareGate again in the desktop session of each requested user
    # who is logged on (connected or disconnected). WinRM runs in a
    # non-interactive session, so a one-time scheduled task with an
    # Interactive principal hands ShareGate.exe to the user's own shell
    # (explorer.exe), then the task is removed. The task never holds the
    # ShareGate process, so removing it cannot end ShareGate.
    $RelaunchBlock = {
        param(
            [string]$InstallFolder,
            [string[]]$UserList,
            [bool]$AllLoggedOn,
            [string]$TaskPrefix,
            [int]$WaitSeconds
        )

        Set-StrictMode -Version Latest
        $ErrorActionPreference = 'Stop'

        $Parts = New-Object -TypeName System.Collections.Generic.List[string]
        $LaunchedCount = 0
        $ProblemCount = 0

        $ExePath = Join-Path -Path $InstallFolder -ChildPath 'ShareGate.exe'
        if (-not (Test-Path -LiteralPath $ExePath -PathType Leaf)) {
            return [pscustomobject]@{
                Summary       = "ShareGate.exe not found at $ExePath"
                LaunchedCount = 0
                ProblemCount  = 1
            }
        }

        $LoggedOn = @(
            Get-Process -Name 'explorer' -IncludeUserName -ErrorAction SilentlyContinue |
                ForEach-Object { [string]$_.UserName } |
                Where-Object { $_ } |
                Sort-Object -Unique
        )

        if ($AllLoggedOn) {
            $Wanted = @($LoggedOn)
        }
        else {
            $Wanted = @($UserList | Where-Object { $_ } | Sort-Object -Unique)
        }

        if ($Wanted.Count -eq 0) {
            return [pscustomobject]@{
                Summary       = 'No user to relaunch ShareGate for.'
                LaunchedCount = 0
                ProblemCount  = 0
            }
        }

        $ExplorerPath = Join-Path -Path $env:SystemRoot -ChildPath 'explorer.exe'

        foreach ($UserName in $Wanted) {
            if (-not (@($LoggedOn) -contains $UserName)) {
                $Parts.Add("$UserName : NotLoggedOn")
                continue
            }

            $Existing = @(
                Get-Process -Name 'ShareGate' -IncludeUserName -ErrorAction SilentlyContinue |
                    Where-Object { [string]$_.UserName -eq $UserName }
            )
            if ($Existing.Count -gt 0) {
                $Parts.Add("$UserName : AlreadyRunning (PID $(@($Existing | ForEach-Object { $_.Id }) -join ', '))")
                continue
            }

            $SafeUser = ($UserName -replace '[^A-Za-z0-9_\-]', '_')
            $TaskName = '{0}-{1}' -f $TaskPrefix, $SafeUser
            $LaunchTime = Get-Date

            try {
                $Action = New-ScheduledTaskAction -Execute $ExplorerPath -Argument ('"{0}"' -f $ExePath)
                $Principal = New-ScheduledTaskPrincipal -UserId $UserName -LogonType Interactive -RunLevel Limited
                $Settings = New-ScheduledTaskSettingsSet -ExecutionTimeLimit ([TimeSpan]::Zero) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
                $null = Register-ScheduledTask -TaskName $TaskName -Action $Action -Principal $Principal -Settings $Settings -Description 'One-time ShareGate relaunch after upgrade (Update-ShareGateFleet). Removed automatically.' -Force
                Start-ScheduledTask -TaskName $TaskName

                $Started = $null
                $Deadline = (Get-Date).AddSeconds($WaitSeconds)
                while ((Get-Date) -lt $Deadline) {
                    Start-Sleep -Seconds 3
                    $Started = @(
                        Get-Process -Name 'ShareGate' -IncludeUserName -ErrorAction SilentlyContinue |
                            Where-Object { [string]$_.UserName -eq $UserName -and $_.StartTime -ge $LaunchTime.AddSeconds(-2) }
                    ) | Select-Object -First 1
                    if ($null -ne $Started) {
                        break
                    }
                }

                if ($null -ne $Started) {
                    $LaunchedCount++
                    $Parts.Add("$UserName : Launched (PID $($Started.Id))")
                }
                else {
                    $ProblemCount++
                    $Parts.Add("$UserName : NotVerified (no ShareGate process within $WaitSeconds s)")
                }
            }
            catch {
                $ProblemCount++
                $Parts.Add("$UserName : Failed ($($_.Exception.Message))")
            }
            finally {
                try {
                    if (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue) {
                        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
                    }
                }
                catch {
                    $ProblemCount++
                    $Parts.Add("$UserName : task $TaskName could not be removed ($($_.Exception.Message))")
                }
            }
        }

        [pscustomobject]@{
            Summary       = ($Parts.ToArray() -join '; ')
            LaunchedCount = $LaunchedCount
            ProblemCount  = $ProblemCount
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
    # Output folder, log, transcript
    # ------------------------------------------------------------------
    if (-not (Test-Path -LiteralPath $OutputDirectory)) {
        $null = New-Item -Path $OutputDirectory -ItemType Directory -Force -WhatIf:$false
    }

    $OriginalWhatIfPreference = $WhatIfPreference
    $WhatIfPreference = $false
    try {
        [string]$ResolvedOutputDirectory = (Resolve-Path -LiteralPath $OutputDirectory).Path
    }
    finally {
        $WhatIfPreference = $OriginalWhatIfPreference
    }

    $RunStartTime = Get-Date
    $RunStamp = $RunStartTime.ToString('yyyyMMdd-HHmmss')
    $script:LogPath = Join-Path -Path $ResolvedOutputDirectory -ChildPath "$ScriptName-$RunStamp.log"
    $TranscriptPath = Join-Path -Path $ResolvedOutputDirectory -ChildPath "$ScriptName-$RunStamp-transcript.log"
    $ResultCsvPath = Join-Path -Path $ResolvedOutputDirectory -ChildPath "$ScriptName-Results-$RunStamp.csv"
    $MsiLogFolder = Join-Path -Path $ResolvedOutputDirectory -ChildPath 'MsiLogs'

    if (-not (Test-Path -LiteralPath $MsiLogFolder)) {
        $null = New-Item -Path $MsiLogFolder -ItemType Directory -Force -WhatIf:$false
    }

    $TranscriptStarted = $false
    try {
        $null = Start-Transcript -LiteralPath $TranscriptPath -WhatIf:$false
        $TranscriptStarted = $true
    }
    catch {
        Write-Warning -Message "Transcript could not be started: $($_.Exception.Message)"
    }

    $ReportZone = $null
    $ReportZoneWarning = ''
    try {
        $ReportZone = [System.TimeZoneInfo]::FindSystemTimeZoneById($ReportTimeZone)
    }
    catch {
        $ReportZoneWarning = "Time zone '$ReportTimeZone' not found; recording local time and UTC only."
    }

    $RunMode = if ($WhatIfPreference) { 'WHATIF (no changes)' } else { 'LIVE' }

    try {
        $CallerIdentityName = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name

        Write-ScriptLog -Message "===== $ScriptName v$ScriptVersion starting - mode: $RunMode =====" -Level INFO
        Write-ScriptLog -Message "Started : $(Get-RunClockText -Moment $RunStartTime -ReportZone $ReportZone)" -Level INFO
        if ($ReportZoneWarning) {
            Write-ScriptLog -Message $ReportZoneWarning -Level WARN
        }
        Write-ScriptLog -Message "Caller: $CallerIdentityName on $env:COMPUTERNAME, PowerShell $($PSVersionTable.PSVersion)" -Level INFO
        Write-ScriptLog -Message "Options: StopIdleShareGate=$($StopIdleShareGate.IsPresent) StopIdlePowerShell=$($StopIdlePowerShell.IsPresent) RestartShareGate=$($RestartShareGate.IsPresent)/$RestartShareGateFor ClearPendingSelfUpdate=$($ClearPendingSelfUpdate.IsPresent)$(if ($PendingProfileFilter) { "[" + ($PendingProfileFilter -join ',') + "]" }) InstallIfMissing=$($InstallIfMissing.IsPresent) BusyIo=${BusyIoKBPerWindow}KB/window RestartIfRequired=$($RestartIfRequired.IsPresent) Authentication=$Authentication IdleSample=${IdleSampleSeconds}s CpuThreshold=$IdleCpuPercentThreshold% IoThreshold=${IdleIoKBThreshold}KB SteadyTolerance=$SteadyIoTolerancePercent%/${SteadyWriteToleranceKB}KB AssumeIdle=$(if ($AssumeIdle) { $AssumeIdle -join ',' } else { 'none' }) RecentWrite=$(if ($RecentWriteMinutes -gt 0) { "${RecentWriteMinutes}min" } else { 'sample window' })" -Level INFO

        # --------------------------------------------------------------
        # Preflight (read-only). Provider read cmdlets such as Resolve-Path
        # and Get-FileHash can be affected by an ambient $WhatIfPreference,
        # so the whole read-only preflight runs with it disabled and the
        # caller's value is restored before any target is processed.
        # --------------------------------------------------------------
        $WhatIfPreference = $false
        try {
            $RequestedVersionText = ''

            if ($ClearPendingSelfUpdate -and -not $PendingProfileFilter) {
                throw 'Use -PendingProfileFilter with -ClearPendingSelfUpdate to name the profiles to clean (for example the migration service accounts); other users'' profiles are never touched.'
            }

            if ($MsiPath) {
                if ($PSBoundParameters.ContainsKey('TargetVersion')) {
                    throw 'Use either -MsiPath or -TargetVersion, not both.'
                }

                if (-not (Test-Path -LiteralPath $MsiPath -PathType Leaf)) {
                    throw "MSI not found: $MsiPath"
                }

                [string]$ResolvedMsiPath = (Resolve-Path -LiteralPath $MsiPath).Path
                Write-ScriptLog -Message "Installer source: local file $ResolvedMsiPath" -Level INFO
            }
            else {
                if ($TargetVersion -eq 'Latest') {
                    $DocumentedVersionText = Get-LatestShareGateVersion -Uri $ReleaseNotesUri
                    Write-ScriptLog -Message "Latest ShareGate Migrate per release notes: $DocumentedVersionText" -Level INFO
                    $RequestedVersionText = $DocumentedVersionText

                    if (-not $DocumentedOnly) {
                        try {
                            $ProbedVersionText = Find-NewerShareGateRelease -StartVersionText $DocumentedVersionText -UriTemplate $DownloadUriTemplate
                            if ([version]$ProbedVersionText -gt [version]$DocumentedVersionText) {
                                $RequestedVersionText = $ProbedVersionText
                                Write-ScriptLog -Message "Download host has a newer release not yet in the release notes: $ProbedVersionText. Using it (no release notes available)." -Level WARN
                            }
                            else {
                                Write-ScriptLog -Message 'Download host has no release newer than the release notes.' -Level INFO
                            }
                        }
                        catch {
                            Write-ScriptLog -Message "Probe for undocumented releases failed ($($_.Exception.Message)); using the documented version $DocumentedVersionText." -Level WARN
                        }
                    }
                }
                else {
                    $RequestedVersionText = $TargetVersion
                    Write-ScriptLog -Message "Pinned target version: $RequestedVersionText" -Level INFO
                }

                $CacheParams = @{
                    VersionText    = $RequestedVersionText
                    CacheDirectory = $InstallerCacheDirectory
                    UriTemplate    = $DownloadUriTemplate
                    Signer         = $ExpectedSigner
                }
                [string]$ResolvedMsiPath = (Resolve-Path -LiteralPath (Get-ShareGateInstaller @CacheParams)).Path
            }

            $MsiSignature = Test-InstallerSignature -Path $ResolvedMsiPath -Signer $ExpectedSigner
            if (-not $MsiSignature.IsTrusted) {
                throw "Safety check failed for $ResolvedMsiPath : $($MsiSignature.Reason)"
            }
            $LocalMsiHash = [string](Get-FileHash -LiteralPath $ResolvedMsiPath -Algorithm SHA256).Hash

            if ([System.IO.Path]::GetExtension($ResolvedMsiPath) -ne '.msi') {
                throw "MsiPath must point to a .msi file: $ResolvedMsiPath"
            }

            if ([string]::IsNullOrWhiteSpace($LocalMsiHash)) {
                throw "Could not hash the MSI: $ResolvedMsiPath"
            }

            $MsiProperties = Get-MsiPropertySet -Path $ResolvedMsiPath -PropertyName @('ProductName', 'ProductVersion', 'ProductCode', 'Manufacturer')

            foreach ($RequiredProperty in @('ProductName', 'ProductVersion')) {
                if (-not $MsiProperties.ContainsKey($RequiredProperty) -or [string]::IsNullOrWhiteSpace($MsiProperties[$RequiredProperty])) {
                    throw "MSI property '$RequiredProperty' could not be read from $ResolvedMsiPath."
                }
            }

            if ($MsiProperties['ProductName'] -notlike '*ShareGate*') {
                throw "Safety check failed: MSI ProductName is '$($MsiProperties['ProductName'])', not a ShareGate product."
            }

            $TargetVersionText = ConvertTo-NormalizedVersion -VersionText $MsiProperties['ProductVersion']
            $TargetVersionObject = $null
            if (-not [version]::TryParse($TargetVersionText, [ref]$TargetVersionObject)) {
                throw "MSI ProductVersion '$($MsiProperties['ProductVersion'])' is not a valid version."
            }

            if ($RequestedVersionText -and ((ConvertTo-NormalizedVersion -VersionText $RequestedVersionText) -ne $TargetVersionText)) {
                throw "Safety check failed: requested $RequestedVersionText but the MSI ProductVersion is $TargetVersionText."
            }

            $MsiFileName = [System.IO.Path]::GetFileName($ResolvedMsiPath)
            $ProductCodeText = if ($MsiProperties.ContainsKey('ProductCode')) { $MsiProperties['ProductCode'] } else { 'NotAvailable' }

            Write-ScriptLog -Message "MSI: $ResolvedMsiPath (signature $($MsiSignature.Status), signer $($MsiSignature.Signer))" -Level INFO
            Write-ScriptLog -Message "MSI product: $($MsiProperties['ProductName']) $TargetVersionText Manufacturer=$($MsiProperties['Manufacturer']) ProductCode=$ProductCodeText SHA256=$LocalMsiHash" -Level INFO

            # --------------------------------------------------------------
            # Preflight: targets
            # --------------------------------------------------------------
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
                        foreach ($CsvRow in $CsvRows) {
                            $Trimmed = ([string]$CsvRow.ComputerName).Trim()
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

            if ($UniqueTargets.Count -eq 0) {
                throw 'No target servers supplied.'
            }

            $InvalidNames = @($UniqueTargets | Where-Object { $_ -ne '.' -and $_ -notmatch '^[A-Za-z0-9]([A-Za-z0-9\-\.]*[A-Za-z0-9])?$' })
            if ($InvalidNames.Count -gt 0) {
                throw "Input-quality failure. Malformed server name(s): $($InvalidNames -join ', ')"
            }

            $CredentialMap = $null
            if ($AccountMapPath) {
                $CredentialMap = Import-CredentialMap -Path $AccountMapPath
                $BrokenEntries = @($CredentialMap.Values | Where-Object { $_.Error })
                Write-ScriptLog -Message "Account map loaded: $($CredentialMap.Count) row(s), $(@($CredentialMap.Values | Where-Object { $null -ne $_.Credential }).Count) credential(s) decrypted, $($BrokenEntries.Count) unusable." -Level INFO
                foreach ($BrokenEntry in $BrokenEntries) {
                    Write-ScriptLog -Message "Account map entry for $($BrokenEntry.ComputerName) is unusable: $($BrokenEntry.Error)" -Level WARN
                }
            }

            Write-ScriptLog -Message "Targets ($($UniqueTargets.Count)): $($UniqueTargets -join ', ')" -Level INFO

        if ($AssumeIdle) {
            $TargetShortNames = @($UniqueTargets | ForEach-Object { ($_ -split '\.')[0] })
            foreach ($AssumedName in $AssumeIdle) {
                if ($TargetShortNames -notcontains ($AssumedName -split '\.')[0]) {
                    Write-ScriptLog -Message "-AssumeIdle lists '$AssumedName', which is not one of the targets; ignored." -Level WARN
                }
            }
        }
        }
        finally {
            $WhatIfPreference = $OriginalWhatIfPreference
        }

        # --------------------------------------------------------------
        # Per-target processing
        # --------------------------------------------------------------
        $Results = [System.Collections.Generic.List[object]]::new()
        $TargetIndex = 0

        foreach ($TargetName in $UniqueTargets) {
            $TargetIndex++
            Write-Progress -Activity "$ScriptName v$ScriptVersion" -Status "[$TargetIndex/$($UniqueTargets.Count)] $TargetName" -PercentComplete ([int](($TargetIndex - 1) / $UniqueTargets.Count * 100))

            $Row = [ordered]@{
                CheckedAt          = (Get-Date).ToString('o')
                CompletedAt        = ''
                InputName          = $TargetName
                ResolvedName       = ''
                IsLocal            = $false
                CredentialSource   = ''
                CredentialUser     = ''
                VersionBefore      = ''
                TargetVersion      = $TargetVersionText
                Outcome            = ''
                Reason             = ''
                ShareGateProcesses = ''
                MaxCpuPercent      = ''
                IoKB               = ''
                IoDetail           = ''
                RecentWriteCount   = ''
                ModuleHostCount    = ''
                ProcessesStopped   = ''
                PowerShellHosts    = ''
                PowerShellStopped  = ''
                PowerShellLeftRunning = ''
                PendingSelfUpdates = ''
                PendingCleared     = ''
                Relaunch           = ''
                MsiExitCode        = ''
                VersionAfter       = ''
                ExeVersionAfter    = ''
                RestartScheduled   = $false
                MsiLog             = ''
                FailureCategory    = ''
                FailureDetail      = ''
                Notes              = ''
            }

            $Session = $null
            $RemoteMsiPath = ''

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
                    }

                    $Row.CredentialUser = if ($null -ne $TargetCredential) { $TargetCredential.UserName } else { $CallerIdentityName }
                }

                # --- DNS / WinRM / session ---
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
                }

                # --- Read current state (no sampling) ---
                $State = Invoke-TargetBlock -Session $Session -ScriptBlock $GetStateBlock -ArgumentList @(0, $RecentWriteMinutes, $IncludePowerShellFlag)

                $FreshInstall = $false
                if ($State.InstalledCount -eq 0) {
                    if (-not $InstallIfMissing) {
                        $Row.Outcome = 'Skipped'
                        $Row.Reason = 'NotInstalled - no machine-wide ShareGate Migrate. Rerun with -InstallIfMissing to install it for all users.'
                        Write-ScriptLog -Message "$TargetName : $($Row.Reason)" -Level WARN
                        continue
                    }

                    if ($State.PerUserExes) {
                        $Row.Outcome = 'Skipped'
                        $Row.Reason = "PerUserInstallFound - ShareGate.exe in a user profile ($($State.PerUserExes)); an all-users install over a per-user one is not supported. Remove the per-user install first."
                        Write-ScriptLog -Message "$TargetName : $($Row.Reason)" -Level WARN
                        continue
                    }

                    $FreshInstall = $true
                    $Row.VersionBefore = 'None'
                    Write-ScriptLog -Message "$TargetName : ShareGate Migrate is not installed; -InstallIfMissing will install $TargetVersionText for all users." -Level INFO
                }

                if ($State.InstalledCount -gt 1) {
                    $Row.FailureCategory = 'AmbiguousInstall'
                    $Row.FailureDetail = "Multiple ShareGate Migrate registrations found: $($State.InstalledVersions)"
                    throw $Row.FailureDetail
                }

                $InstalledVersion = $null
                if (-not $FreshInstall) {
                    $Row.VersionBefore = ConvertTo-NormalizedVersion -VersionText $State.InstalledVersions
                    if (-not [version]::TryParse($Row.VersionBefore, [ref]$InstalledVersion)) {
                        $Row.FailureCategory = 'UnreadableVersion'
                        $Row.FailureDetail = "Installed version '$($State.InstalledVersions)' could not be parsed."
                        throw $Row.FailureDetail
                    }
                }

                if (-not $FreshInstall -and $InstalledVersion -eq $TargetVersionObject) {
                    $Row.Outcome = 'AlreadyCompliant'
                    $Row.Reason = "Already at $TargetVersionText."
                    $Row.VersionAfter = $Row.VersionBefore
                    $Row.ExeVersionAfter = ConvertTo-NormalizedVersion -VersionText $State.ExeVersion
                    Write-ScriptLog -Message "$TargetName : AlreadyCompliant ($TargetVersionText) - no change." -Level SUCCESS
                    continue
                }

                if (-not $FreshInstall -and $InstalledVersion -gt $TargetVersionObject) {
                    $Row.Outcome = 'Skipped'
                    $Row.Reason = "InstalledNewer - installed $($Row.VersionBefore) is newer than the MSI ($TargetVersionText)."
                    Write-ScriptLog -Message "$TargetName : $($Row.Reason)" -Level WARN
                    continue
                }

                # --- Elevation is required for activity checks and installation ---
                if (-not $State.IsElevated) {
                    $Row.FailureCategory = 'NotElevated'
                    $Row.FailureDetail = "Session identity $($State.ExecutionIdentity) is not elevated on the target."
                    throw $Row.FailureDetail
                }

                # --- Activity check ---
                $NeedsStop = $false
                $ShareGateIdsToStop = @()
                $PowerShellIdsToStop = @()
                $PowerShellLeftRunning = [System.Collections.Generic.List[string]]::new()
                $StoppedShareGateOwners = @()

                $Row.PowerShellHosts = $State.PowerShellSummary
                $Row.PendingSelfUpdates = $State.PendingUpdates
                if ($State.PendingUpdates) {
                    Write-ScriptLog -Message "$TargetName : ShareGate in-app update installer(s) waiting in user profiles: $($State.PendingUpdates)" -Level INFO
                }

                $TargetShortName = ($TargetName -split '\.')[0]
                $OperatorAssertedIdle = ($null -ne $AssumeIdle) -and (@($AssumeIdle | ForEach-Object { ($_ -split '\.')[0] }) -contains $TargetShortName)
                $StatePowerShellIds = @(@($State.PowerShellIds) | Where-Object { $null -ne $_ })
                $HasPowerShellToStop = $StopIdlePowerShell.IsPresent -and $StatePowerShellIds.Count -gt 0

                if ($OperatorAssertedIdle -and (@($State.ProcessIds).Count -gt 0 -or $State.UninspectableHostCount -gt 0 -or $State.ModuleHostCount -gt 0 -or $HasPowerShellToStop)) {
                    $Row.ShareGateProcesses = $State.ProcessSummary
                    $Row.ModuleHostCount = $State.ModuleHostCount
                    $Row.Notes = 'Operator asserted idle (-AssumeIdle); activity sampling skipped.'

                    if ($State.ModuleHostCount -gt 0 -and -not $StopIdlePowerShell) {
                        $Row.Outcome = 'Skipped'
                        $Row.Reason = "InUseBusy - $($State.ModuleHostCount) PowerShell host(s) with a ShareGate module loaded; -AssumeIdle alone does not override this. Add -StopIdlePowerShell to close them."
                        Write-ScriptLog -Message "$TargetName : $($Row.Reason) Not touched." -Level WARN
                        continue
                    }

                    Write-ScriptLog -Message "$TargetName : operator asserted idle (-AssumeIdle); activity sampling skipped. ShareGate: $(if ($State.ProcessSummary) { $State.ProcessSummary } else { 'not running' }); PowerShell: $(if ($State.PowerShellSummary) { $State.PowerShellSummary } else { 'none' })" -Level WARN

                    $ShareGateIdsToStop = @($State.ProcessIds)
                    if ($StopIdlePowerShell) {
                        $PowerShellIdsToStop = $StatePowerShellIds
                    }

                    if ($ShareGateIdsToStop.Count -gt 0) {
                        if (-not $StopIdleShareGate) {
                            $Row.Outcome = 'Skipped'
                            $Row.Reason = 'InUseIdle - operator asserted idle, but -StopIdleShareGate was not supplied.'
                            Write-ScriptLog -Message "$TargetName : $($Row.Reason)" -Level WARN
                            continue
                        }
                        $StoppedShareGateOwners = @(@($State.ShareGateOwners) | Where-Object { $_ })
                    }
                }
                elseif (@($State.ProcessIds).Count -gt 0 -or $State.ModuleHostCount -gt 0 -or $State.UninspectableHostCount -gt 0 -or $HasPowerShellToStop) {
                    Write-ScriptLog -Message "$TargetName : activity check (2 x ${IdleSampleSeconds}s, per process; PowerShell hosts sampled: $($StopIdlePowerShell.IsPresent))..." -Level INFO
                    $Activity = Invoke-TargetBlock -Session $Session -ScriptBlock $GetStateBlock -ArgumentList @($IdleSampleSeconds, $RecentWriteMinutes, $IncludePowerShellFlag)

                    $Row.ShareGateProcesses = $Activity.ProcessSummary
                    $Row.PowerShellHosts = $Activity.PowerShellSummary
                    $Row.MaxCpuPercent = $Activity.MaxCpuPercent
                    $Row.IoKB = $Activity.IoKB

                    Write-ScriptLog -Message ("{0} : measured CPU={1}% I/O={2}KB appDataWrites={3} storeWrites={4} moduleHosts={5} uninspectable={6}" -f $TargetName, $Activity.MaxCpuPercent, $Activity.IoKB, $Activity.RecentWriteCount, $Activity.StoreWriteCount, $Activity.ModuleHostCount, $Activity.UninspectableHostCount) -Level INFO
                    $Row.RecentWriteCount = $Activity.RecentWriteCount
                    $Row.ModuleHostCount = $Activity.ModuleHostCount
                    $Row.Notes = $Activity.Notes

                    $BusyReasons = [System.Collections.Generic.List[string]]::new()
                    $UnknownReasons = [System.Collections.Generic.List[string]]::new()
                    $ActivePowerShellIds = [System.Collections.Generic.List[int]]::new()

                    # Without -StopIdlePowerShell a loaded ShareGate module is
                    # treated as a running migration (1.6.0 behaviour). With it,
                    # each such host is judged by its own CPU and I/O below.
                    if ($Activity.ModuleHostCount -gt 0 -and -not $StopIdlePowerShell) {
                        $BusyReasons.Add("$($Activity.ModuleHostCount) PowerShell host(s) with ShareGate module loaded (add -StopIdlePowerShell to check them for activity)")
                    }

                    # Per-process I/O verdict across the two windows.
                    $IoDetailParts = [System.Collections.Generic.List[string]]::new()
                    $SampledIdArray = @($Activity.SampledIds)
                    $Window1Array = @($Activity.IoWindow1KB)
                    $Window2Array = @($Activity.IoWindow2KB)
                    $WriteArray = @($Activity.WriteKB)
                    $CpuArray = @($Activity.SampledCpu)
                    $KindArray = @($Activity.SampledKinds)

                    for ($Index = 0; $Index -lt $SampledIdArray.Count; $Index++) {
                        $Window1Value = [double]$Window1Array[$Index]
                        $Window2Value = [double]$Window2Array[$Index]
                        $WriteValue = [double]$WriteArray[$Index]
                        $CpuValue = if ($Index -lt $CpuArray.Count) { [double]$CpuArray[$Index] } else { [double]0 }
                        $KindValue = if ($Index -lt $KindArray.Count) { [string]$KindArray[$Index] } else { 'ShareGate' }
                        $LargerWindow = [math]::Max($Window1Value, $Window2Value)

                        $SmallerWindow = [math]::Min($Window1Value, $Window2Value)

                        # 1.7.1: per-process I/O counters on these servers are
                        # shared between processes of the same session, so a
                        # burst in one window is not evidence of a copy. A
                        # process counts as busy only on its own CPU, or on
                        # I/O that stays above -BusyIoKBPerWindow in BOTH
                        # windows (a copy moves tens of MB per second).
                        $CpuBusy = $CpuValue -gt $IdleCpuPercentThreshold
                        $IoSustained = $SmallerWindow -gt $BusyIoKBPerWindow

                        if ($CpuBusy -or $IoSustained) {
                            $Pattern = 'active'
                        }
                        elseif ($LargerWindow -le $IdleIoKBThreshold) {
                            $Pattern = 'quiet'
                        }
                        elseif ($WriteValue -le $SteadyWriteToleranceKB -and [math]::Abs($Window1Value - $Window2Value) -le [math]::Max(1, $LargerWindow * $SteadyIoTolerancePercent / 100)) {
                            $Pattern = 'steady-timer'
                        }
                        else {
                            $Pattern = 'burst'
                        }

                        if ($Pattern -eq 'active') {
                            if ($KindValue -eq 'PowerShell') {
                                # A busy PowerShell window without the ShareGate
                                # module does not block the upgrade; it is left
                                # running and reported.
                                $ActivePowerShellIds.Add([int]$SampledIdArray[$Index])
                                $PowerShellLeftRunning.Add(('PID {0} (CPU {1}%, I/O {2}/{3} KB)' -f $SampledIdArray[$Index], $CpuValue, $Window1Value, $Window2Value))
                            }
                            else {
                                $ActiveWhy = @()
                                if ($CpuBusy) { $ActiveWhy += "CPU $CpuValue% > $IdleCpuPercentThreshold%" }
                                if ($IoSustained) { $ActiveWhy += "I/O $Window1Value/$Window2Value KB above $BusyIoKBPerWindow KB in both windows" }
                                $BusyReasons.Add("PID $($SampledIdArray[$Index]) ($KindValue) $($ActiveWhy -join ', ')")
                            }
                        }

                        $IoDetailParts.Add(('PID {0} {1}: CPU {2}%, {3}/{4} KB, writes {5} KB, {6}' -f $SampledIdArray[$Index], $KindValue, $CpuValue, $Window1Value, $Window2Value, $WriteValue, $Pattern))
                    }

                    $Row.IoDetail = $IoDetailParts -join '; '
                    if ($IoDetailParts.Count -gt 0) {
                        Write-ScriptLog -Message "$TargetName : per-process activity (window1/window2): $($Row.IoDetail)" -Level INFO
                    }
                    if ($Activity.RecentWriteCount -gt 0) {
                        $WriteWindowLabel = if ($RecentWriteMinutes -gt 0) { "in last $RecentWriteMinutes min" } else { "during the $(2 * $IdleSampleSeconds)s sample" }
                        $BusyReasons.Add("$($Activity.RecentWriteCount) app data write(s) $WriteWindowLabel")
                    }
                    if ($Activity.UninspectableHostCount -gt 0) {
                        $UnknownReasons.Add("$($Activity.UninspectableHostCount) PowerShell host(s) could not be inspected")
                    }
                    if ($Activity.UnresolvedOwnerCount -gt 0) {
                        $UnknownReasons.Add('process owner/app data could not be fully checked')
                    }

                    if ($BusyReasons.Count -gt 0) {
                        $Row.Outcome = 'Skipped'
                        $Row.Reason = "InUseBusy - $($BusyReasons -join '; ')"
                        Write-ScriptLog -Message "$TargetName : $($Row.Reason). Not touched." -Level WARN
                        continue
                    }

                    if ($UnknownReasons.Count -gt 0) {
                        $Row.Outcome = 'Skipped'
                        $Row.Reason = "InUseUnknown - $($UnknownReasons -join '; ')"
                        Write-ScriptLog -Message "$TargetName : $($Row.Reason). Not touched." -Level WARN
                        continue
                    }

                    $ShareGateIdsToStop = @($Activity.ProcessIds)
                    if ($StopIdlePowerShell) {
                        $PowerShellIdsToStop = @(@($Activity.PowerShellIds) | Where-Object { $null -ne $_ -and -not $ActivePowerShellIds.Contains([int]$_) })
                    }

                    if ($ShareGateIdsToStop.Count -gt 0) {
                        if (-not $StopIdleShareGate) {
                            $Row.Outcome = 'Skipped'
                            $Row.Reason = "InUseIdle - ShareGate open but idle (max CPU $($Activity.MaxCpuPercent)%, I/O $($Row.IoDetail), no app data writes). Rerun with -StopIdleShareGate to stop it and upgrade."
                            Write-ScriptLog -Message "$TargetName : $($Row.Reason)" -Level WARN
                            continue
                        }
                        $StoppedShareGateOwners = @(@($Activity.ShareGateOwners) | Where-Object { $_ })
                    }
                }

                $ProcessIdsToStop = @(@($ShareGateIdsToStop) + @($PowerShellIdsToStop) | Where-Object { $null -ne $_ } | Sort-Object -Unique)
                $NeedsStop = $ProcessIdsToStop.Count -gt 0

                if ($PowerShellLeftRunning.Count -gt 0) {
                    $Row.PowerShellLeftRunning = $PowerShellLeftRunning -join '; '
                    Write-ScriptLog -Message "$TargetName : busy PowerShell window(s) without the ShareGate module left running: $($Row.PowerShellLeftRunning)" -Level WARN
                }

                # --- Planned action / WhatIf short-circuit ---
                $StopParts = [System.Collections.Generic.List[string]]::new()
                if ($ShareGateIdsToStop.Count -gt 0) {
                    $StopParts.Add("stop idle ShareGate (PID $($ShareGateIdsToStop -join ', '))")
                }
                if ($PowerShellIdsToStop.Count -gt 0) {
                    $StopParts.Add("close idle PowerShell window(s) (PID $($PowerShellIdsToStop -join ', '))")
                }

                $PlannedAction = if ($FreshInstall) { "install ShareGate Migrate $TargetVersionText for all users (not installed)" } else { "upgrade ShareGate Migrate $($Row.VersionBefore) -> $TargetVersionText" }
                if ($StopParts.Count -gt 0) {
                    $PlannedAction = '{0}, then {1}' -f ($StopParts -join ' and '), $PlannedAction
                }
                if ($ClearPendingSelfUpdate -and $State.PendingUpdates) {
                    $PlannedAction += ', then remove waiting in-app update installer(s) not newer than the new version'
                }
                if ($RestartShareGate) {
                    if ($RestartShareGateFor -eq 'AllLoggedOn') {
                        $PlannedAction += ', then reopen ShareGate for every logged-on user'
                    }
                    elseif ($StoppedShareGateOwners.Count -gt 0) {
                        $PlannedAction += ", then reopen ShareGate for $($StoppedShareGateOwners -join ', ')"
                    }
                    else {
                        $PlannedAction += ', then no reopen (ShareGate was not open; use -RestartShareGateFor AllLoggedOn to open it)'
                    }
                }
                $PlannedAction = $PlannedAction.Substring(0, 1).ToUpperInvariant() + $PlannedAction.Substring(1)

                if ($WhatIfPreference) {
                    $null = $PSCmdlet.ShouldProcess($TargetName, $PlannedAction)
                    $Row.Outcome = 'WhatIf'
                    $Row.Reason = "Would: $PlannedAction"
                    Write-ScriptLog -Message "$TargetName : WhatIf - $PlannedAction" -Level INFO
                    continue
                }

                # --- Stop idle ShareGate / PowerShell ---
                if ($NeedsStop) {
                    if (-not $PSCmdlet.ShouldProcess($TargetName, ($StopParts -join ' and '))) {
                        $Row.Outcome = 'Skipped'
                        $Row.Reason = 'Declined stopping ShareGate/PowerShell.'
                        continue
                    }

                    $StopResult = Invoke-TargetBlock -Session $Session -ScriptBlock $StopProcessBlock -ArgumentList @(, [int[]]$ProcessIdsToStop)
                    $Row.ProcessesStopped = $ShareGateIdsToStop -join ', '
                    $Row.PowerShellStopped = $PowerShellIdsToStop -join ', '

                    if ($StopResult.Errors) {
                        $Row.Notes = (@($Row.Notes, "Stop: $($StopResult.Errors)") | Where-Object { $_ }) -join ' | '
                    }

                    if ($StopResult.RemainingCount -gt 0 -or $StopResult.RemainingRequestedCount -gt 0) {
                        $Row.FailureCategory = 'StopFailed'
                        $Row.FailureDetail = "Still running after stop: ShareGate PIDs '$($StopResult.RemainingIds)', requested PIDs '$($StopResult.RemainingRequestedIds)'. $($StopResult.Errors)"
                        throw $Row.FailureDetail
                    }

                    Write-ScriptLog -Message "$TargetName : stopped ShareGate PID(s) '$($Row.ProcessesStopped)' and PowerShell PID(s) '$($Row.PowerShellStopped)'; none remaining." -Level INFO
                }

                # --- Install ---
                $InstallVerb = if ($FreshInstall) { "Install ShareGate Migrate $TargetVersionText for all users" } else { "Upgrade ShareGate Migrate $($Row.VersionBefore) -> $TargetVersionText" }
                if (-not $PSCmdlet.ShouldProcess($TargetName, $InstallVerb)) {
                    $Row.Outcome = 'Skipped'
                    $Row.Reason = 'Declined upgrade.'
                    continue
                }

                $LogFileName = "ShareGate-$TargetVersionText-$RunStamp.log"

                if ($IsLocal) {
                    $PackagePath = $ResolvedMsiPath
                    $TargetLogPath = Join-Path -Path $MsiLogFolder -ChildPath "$($env:COMPUTERNAME)-$LogFileName"
                }
                else {
                    $null = Invoke-TargetBlock -Session $Session -ScriptBlock $PrepareFolderBlock -ArgumentList @($RemoteWorkFolder)
                    $RemoteMsiPath = Join-Path -Path $RemoteWorkFolder -ChildPath $MsiFileName

                    Copy-Item -LiteralPath $ResolvedMsiPath -Destination $RemoteMsiPath -ToSession $Session -Force

                    $RemoteHash = Invoke-TargetBlock -Session $Session -ScriptBlock $GetHashBlock -ArgumentList @($RemoteMsiPath)
                    if ($RemoteHash.Hash -ne $LocalMsiHash) {
                        $Row.FailureCategory = 'CopyVerificationFailed'
                        $Row.FailureDetail = "Remote MSI hash '$($RemoteHash.Hash)' does not match local '$LocalMsiHash'."
                        throw $Row.FailureDetail
                    }

                    $PackagePath = $RemoteMsiPath
                    $TargetLogPath = Join-Path -Path $RemoteWorkFolder -ChildPath $LogFileName
                }

                Write-ScriptLog -Message "$TargetName : running msiexec (timeout $InstallTimeoutMinutes min)..." -Level INFO
                $InstallResult = Invoke-TargetBlock -Session $Session -ScriptBlock $InstallBlock -ArgumentList @($PackagePath, $TargetLogPath, $InstallTimeoutMinutes)

                # Bring the MSI log back for remote targets.
                if ($IsLocal) {
                    $Row.MsiLog = $TargetLogPath
                }
                else {
                    $LocalLogCopy = Join-Path -Path $MsiLogFolder -ChildPath "$TargetName-$LogFileName"
                    try {
                        Copy-Item -LiteralPath $TargetLogPath -Destination $LocalLogCopy -FromSession $Session -Force
                        $Row.MsiLog = $LocalLogCopy
                    }
                    catch {
                        $Row.MsiLog = "$TargetLogPath (on target; copy back failed: $($_.Exception.Message))"
                    }
                }

                if ($InstallResult.TimedOut) {
                    $Row.FailureCategory = 'InstallTimeout'
                    $Row.FailureDetail = "msiexec PID $($InstallResult.ProcessId) did not finish within $InstallTimeoutMinutes min; it was left running. Check the MSI log."
                    throw $Row.FailureDetail
                }

                $Row.MsiExitCode = $InstallResult.ExitCode

                # --- Independent verification ---
                $After = Invoke-TargetBlock -Session $Session -ScriptBlock $GetStateBlock -ArgumentList @(0, $RecentWriteMinutes, $IncludePowerShellFlag)
                $Row.VersionAfter = ConvertTo-NormalizedVersion -VersionText $After.InstalledVersions
                $Row.ExeVersionAfter = ConvertTo-NormalizedVersion -VersionText $After.ExeVersion

                $RegistryOk = ($After.InstalledCount -eq 1) -and ($Row.VersionAfter -eq $TargetVersionText)
                $ExeOk = ($Row.ExeVersionAfter -eq $TargetVersionText)

                switch ($InstallResult.ExitCode) {
                    0 {
                        if ($RegistryOk -and $ExeOk) {
                            $Row.Outcome = 'Changed'
                            $Row.Reason = if ($FreshInstall) { "Installed $TargetVersionText for all users (was not installed); registry and ShareGate.exe verified." } else { "Upgraded $($Row.VersionBefore) -> $TargetVersionText; registry and ShareGate.exe verified." }
                            Write-ScriptLog -Message "$TargetName : $($Row.Reason)" -Level SUCCESS
                        }
                        else {
                            $Row.FailureCategory = 'VerificationFailed'
                            $Row.FailureDetail = "msiexec returned 0 but verification shows registry '$($After.InstalledVersions)' and exe '$($After.ExeVersion)'."
                            throw $Row.FailureDetail
                        }
                    }
                    3010 {
                        if ($RegistryOk) {
                            $Row.Outcome = 'ChangedRebootRequired'
                            $Row.Reason = "Upgraded to $TargetVersionText; restart required to finish (ShareGate.exe currently $($Row.ExeVersionAfter))."
                            Write-ScriptLog -Message "$TargetName : $($Row.Reason)" -Level WARN
                        }
                        else {
                            $Row.FailureCategory = 'VerificationFailed'
                            $Row.FailureDetail = "msiexec returned 3010 but registry shows '$($After.InstalledVersions)'."
                            throw $Row.FailureDetail
                        }
                    }
                    1618 {
                        $Row.FailureCategory = 'InstallerBusy'
                        $Row.FailureDetail = 'msiexec 1618: another installation is in progress on the target. Rerun later.'
                        throw $Row.FailureDetail
                    }
                    default {
                        $Row.FailureCategory = 'InstallFailed'
                        $Row.FailureDetail = "msiexec exit code $($InstallResult.ExitCode). See MSI log: $($Row.MsiLog)"
                        throw $Row.FailureDetail
                    }
                }

                # --- Waiting in-app updates (optional) ---
                if ($ClearPendingSelfUpdate -and $After.PendingUpdates) {
                    if ($PSCmdlet.ShouldProcess($TargetName, "Remove waiting ShareGate in-app update installer(s) not newer than $TargetVersionText")) {
                        try {
                            $ClearResult = Invoke-TargetBlock -Session $Session -ScriptBlock $ClearPendingBlock -ArgumentList @($Row.VersionAfter, [string[]]$PendingProfileFilter)
                            $Row.PendingCleared = $ClearResult.Removed
                            if ($ClearResult.Removed) {
                                Write-ScriptLog -Message "$TargetName : removed waiting in-app update installer(s): $($ClearResult.Removed)" -Level INFO
                            }
                            if ($ClearResult.Kept) {
                                Write-ScriptLog -Message "$TargetName : kept waiting installer(s): $($ClearResult.Kept)" -Level INFO
                            }
                            if ($ClearResult.Errors) {
                                Write-ScriptLog -Message "$TargetName : could not remove: $($ClearResult.Errors)" -Level WARN
                                $Row.Notes = (@($Row.Notes, "Pending clear: $($ClearResult.Errors)") | Where-Object { $_ }) -join ' | '
                            }
                        }
                        catch {
                            Write-ScriptLog -Message "$TargetName : waiting-update cleanup failed ($($_.Exception.Message)); upgrade itself is verified." -Level WARN
                            $Row.Notes = (@($Row.Notes, "Pending clear failed: $($_.Exception.Message)") | Where-Object { $_ }) -join ' | '
                        }
                    }
                }

                # --- Reopen ShareGate (optional) ---
                if ($RestartShareGate) {
                    if ($Row.Outcome -ne 'Changed') {
                        $Row.Relaunch = 'Skipped - restart of the server pending (msiexec 3010); open ShareGate after the restart.'
                        Write-ScriptLog -Message "$TargetName : $($Row.Relaunch)" -Level WARN
                    }
                    elseif ($RestartShareGateFor -eq 'StoppedOwners' -and $StoppedShareGateOwners.Count -eq 0) {
                        $Row.Relaunch = 'None - ShareGate was not open before the upgrade.'
                        Write-ScriptLog -Message "$TargetName : $($Row.Relaunch)" -Level INFO
                    }
                    elseif ([string]::IsNullOrWhiteSpace([string]$After.InstallLocation)) {
                        $Row.Relaunch = 'Failed - install folder not found in the registry.'
                        Write-ScriptLog -Message "$TargetName : $($Row.Relaunch)" -Level WARN
                    }
                    elseif ($PSCmdlet.ShouldProcess($TargetName, "Reopen ShareGate ($RestartShareGateFor)")) {
                        try {
                            $RelaunchArgs = @(
                                [string]$After.InstallLocation,
                                [string[]]$StoppedShareGateOwners,
                                [bool]($RestartShareGateFor -eq 'AllLoggedOn'),
                                "ShareGateFleet-Relaunch-$RunStamp",
                                $RelaunchWaitSeconds
                            )
                            $RelaunchResult = Invoke-TargetBlock -Session $Session -ScriptBlock $RelaunchBlock -ArgumentList $RelaunchArgs
                            $Row.Relaunch = $RelaunchResult.Summary
                            $RelaunchLevel = if ($RelaunchResult.ProblemCount -gt 0) { 'WARN' } else { 'SUCCESS' }
                            Write-ScriptLog -Message "$TargetName : reopen ShareGate: $($RelaunchResult.Summary)" -Level $RelaunchLevel
                        }
                        catch {
                            $Row.Relaunch = "Failed - $($_.Exception.Message)"
                            Write-ScriptLog -Message "$TargetName : reopen ShareGate failed ($($_.Exception.Message)); upgrade itself is verified." -Level WARN
                        }
                    }
                }

                # --- Optional restart ---
                if ($Row.Outcome -eq 'ChangedRebootRequired' -and $RestartIfRequired) {
                    if ($IsLocal) {
                        $Row.Reason += ' Local machine is never restarted by this script; restart it manually.'
                    }
                    elseif ($PSCmdlet.ShouldProcess($TargetName, 'Restart computer in 60 seconds to complete the ShareGate upgrade')) {
                        $RestartResult = Invoke-TargetBlock -Session $Session -ScriptBlock $RestartBlock -ArgumentList @(60, "ShareGate Migrate upgrade to $TargetVersionText ($ScriptName v$ScriptVersion)")
                        if ($RestartResult.ExitCode -eq 0) {
                            $Row.RestartScheduled = $true
                            $Row.Outcome = 'RestartScheduled'
                            Write-ScriptLog -Message "$TargetName : restart scheduled in 60 seconds." -Level WARN
                        }
                        else {
                            $Row.Reason += " Restart scheduling failed (shutdown.exe exit $($RestartResult.ExitCode))."
                            Write-ScriptLog -Message "$TargetName : shutdown.exe exit $($RestartResult.ExitCode); restart NOT scheduled." -Level ERROR
                        }
                    }
                }
            }
            catch {
                $Row.Outcome = 'Failed'
                if (-not $Row.FailureCategory) {
                    $Row.FailureCategory = 'Unexpected'
                    $Row.FailureDetail = $_.Exception.Message
                }
                Write-ScriptLog -Message "$TargetName failed [$($Row.FailureCategory)]: $($Row.FailureDetail)" -Level ERROR
            }
            finally {
                if ($null -ne $Session) {
                    if ($RemoteMsiPath) {
                        try {
                            $null = Invoke-TargetBlock -Session $Session -ScriptBlock $RemoveFileBlock -ArgumentList @($RemoteMsiPath)
                        }
                        catch {
                            Write-ScriptLog -Message "$TargetName : could not remove $RemoteMsiPath ($($_.Exception.Message))." -Level WARN
                        }
                    }
                    Remove-PSSession -Session $Session -ErrorAction SilentlyContinue -WhatIf:$false
                }
                $Row.CompletedAt = (Get-Date).ToString('o')
                $Results.Add([pscustomobject]$Row)
            }
        }

        Write-Progress -Activity "$ScriptName v$ScriptVersion" -Completed

        # --------------------------------------------------------------
        # Assertions, export, summary
        # --------------------------------------------------------------
        if ($Results.Count -ne $UniqueTargets.Count) {
            throw "Assertion failed: $($Results.Count) result rows for $($UniqueTargets.Count) targets."
        }

        $Unclassified = @($Results | Where-Object { -not $_.Outcome })
        if ($Unclassified.Count -gt 0) {
            throw "Assertion failed: target(s) without an outcome: $(@($Unclassified | ForEach-Object { $_.InputName }) -join ', ')"
        }

        $Results | Export-Csv -LiteralPath $ResultCsvPath -Encoding utf8NoBOM -WhatIf:$false

        Write-ScriptLog -Message '----- Summary -----' -Level INFO
        Write-ScriptLog -Message "Mode: $RunMode  Target version: $TargetVersionText  Total: $($Results.Count)" -Level INFO

        foreach ($OutcomeGroup in @($Results | Group-Object -Property Outcome | Sort-Object -Property Name)) {
            Write-ScriptLog -Message ('{0}: {1} ({2})' -f $OutcomeGroup.Name, $OutcomeGroup.Count, (@($OutcomeGroup.Group | ForEach-Object { $_.InputName }) -join ', ')) -Level INFO
        }

        foreach ($FailedRow in @($Results | Where-Object { $_.Outcome -eq 'Failed' })) {
            Write-ScriptLog -Message "FAILED $($FailedRow.InputName) [$($FailedRow.FailureCategory)]: $($FailedRow.FailureDetail)" -Level ERROR
        }

        # State-aware guidance
        $CountOf = { param($Name) @($Results | Where-Object { $_.Outcome -eq $Name }).Count }
        $Busy = @($Results | Where-Object { $_.Reason -like 'InUseBusy*' -or $_.Reason -like 'InUseUnknown*' })
        $IdleSkipped = @($Results | Where-Object { $_.Reason -like 'InUseIdle*' })
        $PendingReboot = @($Results | Where-Object { $_.Outcome -eq 'ChangedRebootRequired' })
        $Upgraded = @($Results | Where-Object { $_.Outcome -in @('Changed', 'ChangedRebootRequired', 'RestartScheduled') })

        if ((& $CountOf 'AlreadyCompliant') -eq $Results.Count) {
            Write-ScriptLog -Message "All targets are already at $TargetVersionText. Nothing to do." -Level SUCCESS
        }
        if ((& $CountOf 'WhatIf') -gt 0) {
            Write-ScriptLog -Message 'WhatIf run: no changes were made. Rerun without -WhatIf to apply the planned actions.' -Level INFO
        }
        if ($Busy.Count -gt 0) {
            Write-ScriptLog -Message "Busy/unknown and left untouched: $(@($Busy | ForEach-Object { $_.InputName }) -join ', '). Rerun after their migrations finish; reruns skip compliant servers." -Level WARN
        }
        if ($IdleSkipped.Count -gt 0) {
            Write-ScriptLog -Message "Idle but open, skipped: $(@($IdleSkipped | ForEach-Object { $_.InputName }) -join ', '). Rerun with -StopIdleShareGate to include them." -Level WARN
        }
        if ($PendingReboot.Count -gt 0) {
            Write-ScriptLog -Message "Restart pending: $(@($PendingReboot | ForEach-Object { $_.InputName }) -join ', '). Restart them in a maintenance window, or rerun with -RestartIfRequired." -Level WARN
        }
        if ((& $CountOf 'RestartScheduled') -gt 0) {
            Write-ScriptLog -Message 'Restarts were scheduled. After they come back, rerun Get-ShareGateFleetInventory.ps1 to verify the final versions.' -Level WARN
        }
        if ($Upgraded.Count -gt 0) {
            Write-ScriptLog -Message 'Upgraded servers: each account that uses ShareGate there should launch ShareGate once (GUI) before running ShareGate PowerShell commands.' -Level INFO
        }
        $LeftRunning = @($Results | Where-Object { $_.PowerShellLeftRunning })
        if ($LeftRunning.Count -gt 0) {
            Write-ScriptLog -Message "Busy PowerShell windows (no ShareGate module) left running on: $(@($LeftRunning | ForEach-Object { $_.InputName }) -join ', '). Check them before closing by hand." -Level WARN
        }
        $RelaunchProblems = @($Results | Where-Object { $_.Relaunch -match 'NotLoggedOn|NotVerified|Failed|Skipped' })
        if ($RelaunchProblems.Count -gt 0) {
            Write-ScriptLog -Message "ShareGate not reopened for every account on: $(@($RelaunchProblems | ForEach-Object { $_.InputName }) -join ', '). See the Relaunch column; open ShareGate by hand there." -Level WARN
        }
        $WaitingUpdates = @($Results | Where-Object { $_.PendingSelfUpdates -and -not $_.PendingCleared })
        if ($WaitingUpdates.Count -gt 0 -and -not $ClearPendingSelfUpdate) {
            Write-ScriptLog -Message "In-app update installers are waiting in user profiles on: $(@($WaitingUpdates | ForEach-Object { $_.InputName }) -join ', '). Add -ClearPendingSelfUpdate to remove those not newer than the installed version." -Level INFO
        }

        Write-ScriptLog -Message "Results CSV: $ResultCsvPath" -Level INFO
        Write-ScriptLog -Message "MSI logs   : $MsiLogFolder" -Level INFO
        Write-ScriptLog -Message "Log        : $script:LogPath" -Level INFO
    }
    finally {
        $RunEndTime = Get-Date
        Write-ScriptLog -Message "Finished: $(Get-RunClockText -Moment $RunEndTime -ReportZone $ReportZone)" -Level INFO
        Write-ScriptLog -Message "Elapsed : $(Format-Elapsed -Duration ($RunEndTime - $RunStartTime))" -Level INFO
        Write-ScriptLog -Message "===== $ScriptName v$ScriptVersion finished - mode: $RunMode =====" -Level INFO

        if ($TranscriptStarted) {
            $null = Stop-Transcript -WhatIf:$false
        }
    }
}

# End of Script
