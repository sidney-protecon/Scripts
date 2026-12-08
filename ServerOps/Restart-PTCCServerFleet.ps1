<#
.SYNOPSIS
    Restarts a list of Windows servers over WinRM, forcing applications
    closed, then waits for each one to come back and verifies it rebooted.

.DESCRIPTION
    Restart-PTCCServerFleet restarts many servers in one run, for example
    when users get stuck at a black "Please wait" screen on Remote Desktop
    and only a restart clears the stuck sessions.

    For each target server the script:

      1. Preflight (read-only): reads the last boot time, signed-in users
         (owners of explorer.exe), the number of sessions (winlogon.exe)
         and sign-in screens (LogonUI.exe), open ShareGate processes,
         running Windows Installer jobs and pending-reboot flags.
      2. Skips the server when:
           - it cannot be reached over WinRM (restart it from the
             hypervisor or console instead);
           - it is the computer running this script, unless -IncludeLocal;
           - ShareGate is open or a Windows Installer job is running,
             unless -Force (confirm with the people using the server
             first: a forced restart closes everything without saving);
           - -AccountMapPath is used and the server has no usable entry.
      3. Asks for ONE confirmation for the whole set (ConfirmImpact High),
         then starts the restart on every remaining server with
         shutdown.exe /r /f /t -DelaySeconds (signed-in users see the
         -Message warning for the delay period).
      4. Polls each server every -PollIntervalSeconds. A server counts as
         restarted only when WinRM answers again AND its last boot time is
         later than the preflight value.
      5. Escalates a server that is still up -EscalateAfterSeconds after
         its delay ran out: Restart-Computer -Force on the server itself.
      6. Reports servers that do not come back within -WaitTimeoutMinutes
         (NotBack: check the console) and servers still up after the
         escalation (StillUp).
      7. When -IncludeLocal is used, the computer running the script is
         restarted LAST, after the results file and log are written, with
         a delay of at least 60 seconds. Its result row says Scheduled.

    Every run writes a log, a transcript and a results CSV to
    -OutputDirectory. -WhatIf runs the read-only preflight and shows the
    plan without restarting anything.

    Target-side code runs in Windows PowerShell 5.1 or PowerShell 7.

.PARAMETER ComputerName
    One or more server names (short names or FQDNs).

.PARAMETER InputPath
    A .txt file (one name per line, # for comments) or a .csv file with a
    ComputerName column. The account map CSV can be used directly.

.PARAMETER AccountMapPath
    CSV with ComputerName and CredentialPath columns. CredentialPath is an
    Export-Clixml PSCredential file (absolute, or relative to the CSV).
    Each server is contacted with its own credential. Without this
    parameter the current identity is used for every server.

.PARAMETER Authentication
    WinRM authentication mechanism. Default Kerberos.

.PARAMETER DelaySeconds
    Seconds between the restart request and the restart, shown to
    signed-in users as a warning. 0 to 600. Default 60.

.PARAMETER Message
    Warning text shown to signed-in users (no double quotes, at most 400
    characters).

.PARAMETER Force
    Restarts servers where ShareGate is open or a Windows Installer job
    is running. Those servers are skipped without it.

.PARAMETER IncludeLocal
    Also restarts the computer running this script, last, after the
    results are written.

.PARAMETER EscalateAfterSeconds
    Seconds after the delay runs out before a server that is still up is
    restarted with Restart-Computer -Force. 60 to 1800. Default 300.

.PARAMETER WaitTimeoutMinutes
    Minutes from the restart request to wait for each server to come
    back. 5 to 120. Default 20.

.PARAMETER PollIntervalSeconds
    Seconds between checks while waiting. 5 to 120. Default 15.

.PARAMETER OutputDirectory
    Folder for the log, transcript and results CSV. Default: Logs next to
    the script.

.PARAMETER ReportTimeZone
    Extra time zone shown in the log next to local time and UTC. Default
    Eastern Standard Time.

.PARAMETER Version
    Prints the script version and exits.

.EXAMPLE
    .\Restart-PTCCServerFleet.ps1 -Version

    Prints Restart-PTCCServerFleet v1.0.1.

.EXAMPLE
    $Map = "$HOME\Documents\Migration\ServiceAccountCredentials\GateCredentialMap.csv"
    .\Restart-PTCCServerFleet.ps1 -InputPath $Map -AccountMapPath $Map -WhatIf

    Preflight only: shows uptime, signed-in users, sessions, open
    ShareGate and the plan for every server in the map. Nothing restarts.

.EXAMPLE
    .\Restart-PTCCServerFleet.ps1 -InputPath $Map -AccountMapPath $Map -Force

    Restarts every reachable server in the map except this computer, even
    where ShareGate is open. Asks once for confirmation.

.EXAMPLE
    .\Restart-PTCCServerFleet.ps1 -ComputerName SRV07, SRV08 -AccountMapPath $Map -Force -Confirm:$false

    Restarts two servers without the confirmation prompt.

.EXAMPLE
    .\Restart-PTCCServerFleet.ps1 -InputPath $Map -AccountMapPath $Map -Force -IncludeLocal

    Restarts the other servers, waits for them, writes the results, then
    restarts this computer last.

.OUTPUTS
    PSCustomObject, one row per server: ComputerName, Outcome, Reason,
    BootBefore, BootAfter, UsersBefore, SessionsBefore, LogonScreensBefore,
    ShareGateOpen, PendingReboot, Escalated, Elapsed, SessionsAfter,
    RemoteDesktopService.

.NOTES
    Version : 1.0.1
    Author  : Sidney
    Updated : 2026-12-07
    Changes :
      - 1.0.1 - First fleet run (7 Dec): with -WhatIf, the local
                preflight skipped the owner lookups (Invoke-CimMethod
                honoured -WhatIf), so the computer running the script
                showed no signed-in users and ShareGate by PID only; and
                Stop-Transcript was skipped, leaving the transcript
                running. Read-only target blocks now ignore -WhatIf and
                the transcript always stops. No change to restart
                behaviour.
      - 1.0.0 - First version. Forced fleet restart with read-only
                preflight, one confirmation, delayed shutdown.exe /r /f,
                escalation with Restart-Computer -Force, verification by
                a newer last boot time, local computer last, log,
                transcript and results CSV.

    Requires: PowerShell 7 on the computer running the script; WinRM and
    local administrator rights on each target.
#>
#Requires -Version 7.0

[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High', DefaultParameterSetName = 'ByName')]
[OutputType([pscustomobject])]
param(
    [Parameter(Mandatory, ParameterSetName = 'ByName', Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string[]]$ComputerName,

    [Parameter(Mandatory, ParameterSetName = 'ByFile')]
    [ValidateNotNullOrEmpty()]
    [string]$InputPath,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateNotNullOrEmpty()]
    [string]$AccountMapPath,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateSet('Default', 'Kerberos', 'Negotiate')]
    [string]$Authentication = 'Kerberos',

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateRange(0, 600)]
    [int]$DelaySeconds = 60,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateLength(1, 400)]
    [ValidatePattern('^[^"]+$')]
    [string]$Message = 'This server restarts shortly to clear stuck sign-in sessions. Save your work and sign out now.',

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [switch]$Force,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [switch]$IncludeLocal,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateRange(60, 1800)]
    [int]$EscalateAfterSeconds = 300,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateRange(5, 120)]
    [int]$WaitTimeoutMinutes = 20,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateRange(5, 120)]
    [int]$PollIntervalSeconds = 15,

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateNotNullOrEmpty()]
    [string]$OutputDirectory = (Join-Path -Path $PSScriptRoot -ChildPath 'Logs'),

    [Parameter(ParameterSetName = 'ByName')]
    [Parameter(ParameterSetName = 'ByFile')]
    [ValidateNotNullOrEmpty()]
    [string]$ReportTimeZone = 'Eastern Standard Time',

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$ScriptName = 'Restart-PTCCServerFleet'
$ScriptVersion = '1.0.1'

if ($Version.IsPresent) {
    Write-Output -InputObject "$ScriptName v$ScriptVersion"
    return
}

# ----------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------
function Write-ScriptLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Text,

        [ValidateSet('INFO', 'WARN', 'ERROR', 'SUCCESS')]
        [string]$Level = 'INFO'
    )

    $Line = '{0} [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss zzz'), $Level, $Text

    if ($script:LogPath) {
        Add-Content -LiteralPath $script:LogPath -Value $Line -Encoding UTF8 -WhatIf:$false
    }

    switch ($Level) {
        'WARN'  { Write-Warning -Message $Text }
        'ERROR' { Write-Warning -Message "ERROR: $Text" }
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

function Get-UtcNow {
    [CmdletBinding()]
    [OutputType([datetime])]
    param()

    return [datetime]::UtcNow
}

function Wait-PollInterval {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [int]$Seconds
    )

    Start-Sleep -Seconds $Seconds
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

function ConvertFrom-BootText {
    [CmdletBinding()]
    [OutputType([datetime])]
    param(
        [Parameter(Mandatory)]
        [string]$Text
    )

    return [datetime]::Parse($Text, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind).ToUniversalTime()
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
        else {
            $Entry.Error = 'CredentialPath is blank.'
        }

        $Map[$MapKey] = $Entry
    }

    return $Map
}

function Invoke-TargetBlock {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [pscustomobject]$Target,

        [Parameter(Mandatory)]
        [scriptblock]$ScriptBlock,

        [object[]]$ArgumentList = @()
    )

    if ($Target.IsLocal) {
        return (& $ScriptBlock @ArgumentList)
    }

    $InvokeParameters = @{
        ComputerName   = $Target.ComputerName
        ScriptBlock    = $ScriptBlock
        ArgumentList   = $ArgumentList
        Authentication = $Authentication
        SessionOption  = $script:RemoteOption
        ErrorAction    = 'Stop'
    }

    if ($null -ne $Target.Credential) {
        $InvokeParameters['Credential'] = $Target.Credential
    }

    return (Invoke-Command @InvokeParameters)
}

# ----------------------------------------------------------------------
# Target-side blocks (Windows PowerShell 5.1 compatible, one flat object)
# ----------------------------------------------------------------------
$PreflightBlock = {
    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Stop'
    $WhatIfPreference = $false

    $Os = Get-CimInstance -ClassName Win32_OperatingSystem
    $Processes = @(Get-CimInstance -ClassName Win32_Process)

    $Users = [System.Collections.Generic.List[string]]::new()
    foreach ($Explorer in @($Processes | Where-Object { $_.Name -eq 'explorer.exe' })) {
        try {
            $Owner = Invoke-CimMethod -InputObject $Explorer -MethodName GetOwner
            if ($Owner.ReturnValue -eq 0 -and $Owner.User) {
                $UserText = '{0}\{1}' -f $Owner.Domain, $Owner.User
                if (-not $Users.Contains($UserText)) {
                    $Users.Add($UserText)
                }
            }
        }
        catch {
            Write-Verbose -Message "Owner lookup failed for PID $($Explorer.ProcessId)."
        }
    }

    $ShareGateOwners = [System.Collections.Generic.List[string]]::new()
    $ShareGateProcesses = @($Processes | Where-Object { $_.Name -eq 'ShareGate.exe' })
    foreach ($ShareGateProcess in $ShareGateProcesses) {
        $OwnerText = "PID $($ShareGateProcess.ProcessId)"
        try {
            $Owner = Invoke-CimMethod -InputObject $ShareGateProcess -MethodName GetOwner
            if ($Owner.ReturnValue -eq 0 -and $Owner.User) {
                $OwnerText = '{0}\{1}' -f $Owner.Domain, $Owner.User
            }
        }
        catch {
            Write-Verbose -Message "Owner lookup failed for PID $($ShareGateProcess.ProcessId)."
        }
        $ShareGateOwners.Add($OwnerText)
    }

    $Installers = @($Processes | Where-Object {
            $_.Name -eq 'msiexec.exe' -and -not ([string]$_.CommandLine -match '\s/V(\s|$)')
        })

    $Pending = [System.Collections.Generic.List[string]]::new()
    if (Test-Path -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') {
        $Pending.Add('ComponentServicing')
    }
    if (Test-Path -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired') {
        $Pending.Add('WindowsUpdate')
    }
    $SessionManager = Get-ItemProperty -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager'
    if ($SessionManager.PSObject.Properties.Name -contains 'PendingFileRenameOperations') {
        $Pending.Add('FileRename')
    }

    [pscustomobject]@{
        HostName        = $env:COMPUTERNAME
        BootUtc         = $Os.LastBootUpTime.ToUniversalTime().ToString('o')
        Users           = ($Users -join '; ')
        UserCount       = $Users.Count
        SessionCount    = @($Processes | Where-Object { $_.Name -eq 'winlogon.exe' }).Count
        LogonUiCount    = @($Processes | Where-Object { $_.Name -eq 'LogonUI.exe' }).Count
        ShareGateCount  = $ShareGateProcesses.Count
        ShareGateOwners = (@($ShareGateOwners | Sort-Object -Unique) -join '; ')
        InstallerCount  = $Installers.Count
        PendingReboot   = ($Pending -join ', ')
    }
}

$RestartBlock = {
    param(
        [int]$Delay,
        [string]$Comment
    )

    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Stop'

    $StartInfo = [System.Diagnostics.ProcessStartInfo]::new()
    $StartInfo.FileName = Join-Path -Path $env:SystemRoot -ChildPath 'System32\shutdown.exe'
    $StartInfo.Arguments = '/r /f /t {0} /d p:4:1 /c "{1}"' -f $Delay, $Comment
    $StartInfo.UseShellExecute = $false
    $StartInfo.RedirectStandardOutput = $true
    $StartInfo.RedirectStandardError = $true
    $StartInfo.CreateNoWindow = $true

    $Process = [System.Diagnostics.Process]::Start($StartInfo)
    $StdOutTask = $Process.StandardOutput.ReadToEndAsync()
    $StdErrText = $Process.StandardError.ReadToEnd()
    $Process.WaitForExit()
    $null = $StdOutTask.Result

    [pscustomobject]@{
        ExitCode = $Process.ExitCode
        StdErr   = ([string]$StdErrText).Trim()
    }
}

$ForceRestartBlock = {
    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Stop'

    Restart-Computer -Force -Confirm:$false
    [pscustomobject]@{ Requested = $true }
}

$ProbeBlock = {
    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Stop'
    $WhatIfPreference = $false

    $Os = Get-CimInstance -ClassName Win32_OperatingSystem
    $Processes = @(Get-CimInstance -ClassName Win32_Process -Filter "Name = 'winlogon.exe' OR Name = 'LogonUI.exe'")
    $TermService = Get-CimInstance -ClassName Win32_Service -Filter "Name = 'TermService'"

    [pscustomobject]@{
        BootUtc      = $Os.LastBootUpTime.ToUniversalTime().ToString('o')
        SessionCount = @($Processes | Where-Object { $_.Name -eq 'winlogon.exe' }).Count
        LogonUiCount = @($Processes | Where-Object { $_.Name -eq 'LogonUI.exe' }).Count
        TermService  = if ($null -eq $TermService) { 'NotFound' } else { [string]$TermService.State }
    }
}

# ----------------------------------------------------------------------
# Output folder, log, transcript
# ----------------------------------------------------------------------
$OriginalWhatIfPreference = $WhatIfPreference
$WhatIfPreference = $false
try {
    if (-not (Test-Path -LiteralPath $OutputDirectory)) {
        $null = New-Item -Path $OutputDirectory -ItemType Directory -Force
    }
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
$script:RemoteOption = New-PSSessionOption -OpenTimeout 20000 -OperationTimeout 60000 -CancelTimeout 10000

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

$RunMode = if ($WhatIfPreference) { 'WHATIF (preflight only, nothing restarts)' } else { 'LIVE' }
$Results = [System.Collections.Generic.List[object]]::new()
$LocalRestart = $null

try {
    $CallerIdentityName = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name

    Write-ScriptLog -Text "===== $ScriptName v$ScriptVersion starting - mode: $RunMode =====" -Level INFO
    Write-ScriptLog -Text "Started : $(Get-RunClockText -Moment $RunStartTime -ReportZone $ReportZone)" -Level INFO
    if ($ReportZoneWarning) {
        Write-ScriptLog -Text $ReportZoneWarning -Level WARN
    }
    Write-ScriptLog -Text "Caller: $CallerIdentityName on $env:COMPUTERNAME, PowerShell $($PSVersionTable.PSVersion) $($PSVersionTable.PSEdition)" -Level INFO
    Write-ScriptLog -Text "Options: Delay=${DelaySeconds}s Force=$($Force.IsPresent) IncludeLocal=$($IncludeLocal.IsPresent) EscalateAfter=${EscalateAfterSeconds}s WaitTimeout=${WaitTimeoutMinutes}min Poll=${PollIntervalSeconds}s Authentication=$Authentication" -Level INFO
    Write-ScriptLog -Text "Output: $ResolvedOutputDirectory" -Level INFO

    # ------------------------------------------------------------------
    # Targets
    # ------------------------------------------------------------------
    $TargetNames = [System.Collections.Generic.List[string]]::new()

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
    else {
        foreach ($Name in $ComputerName) {
            $Trimmed = ([string]$Name).Trim()
            if ($Trimmed) {
                $TargetNames.Add($Trimmed)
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
        Write-ScriptLog -Text "Account map loaded: $($CredentialMap.Count) row(s), $(@($CredentialMap.Values | Where-Object { $null -ne $_.Credential }).Count) credential(s) decrypted." -Level INFO
    }

    Write-ScriptLog -Text "Targets ($($UniqueTargets.Count)): $($UniqueTargets -join ', ')" -Level INFO

    # ------------------------------------------------------------------
    # Preflight (read-only)
    # ------------------------------------------------------------------
    $Planned = [System.Collections.Generic.List[object]]::new()

    foreach ($TargetName in $UniqueTargets) {
        $Row = [pscustomobject]@{
            ComputerName         = $TargetName
            Outcome              = ''
            Reason               = ''
            BootBefore           = ''
            BootAfter            = ''
            UsersBefore          = ''
            SessionsBefore       = ''
            LogonScreensBefore   = ''
            ShareGateOpen        = ''
            PendingReboot        = ''
            Escalated            = $false
            Elapsed              = ''
            SessionsAfter        = ''
            RemoteDesktopService = ''
        }
        $Results.Add($Row)

        $Target = [pscustomobject]@{
            ComputerName = $TargetName
            IsLocal      = (Test-IsLocalTarget -Name $TargetName)
            Credential   = $null
            Row          = $Row
            BootBefore   = [datetime]::MinValue
            Initiated    = [datetime]::MinValue
            DelayUsed    = $DelaySeconds
            Escalated    = $false
            EscalatedAt  = [datetime]::MinValue
            SeenDown     = $false
            Done         = $false
        }

        if ($null -ne $CredentialMap -and -not $Target.IsLocal) {
            $MapKey = ($TargetName -split '\.')[0]
            if (-not $CredentialMap.ContainsKey($MapKey)) {
                $Row.Outcome = 'Skipped'
                $Row.Reason = 'NotInAccountMap'
                Write-ScriptLog -Text "${TargetName}: skipped - not in the account map." -Level WARN
                continue
            }
            if ($CredentialMap[$MapKey].Error) {
                $Row.Outcome = 'Skipped'
                $Row.Reason = "CredentialUnusable: $($CredentialMap[$MapKey].Error)"
                Write-ScriptLog -Text "${TargetName}: skipped - $($Row.Reason)" -Level WARN
                continue
            }
            $Target.Credential = $CredentialMap[$MapKey].Credential
        }

        try {
            $State = Invoke-TargetBlock -Target $Target -ScriptBlock $PreflightBlock
        }
        catch {
            $Row.Outcome = 'Skipped'
            $Row.Reason = "Unreachable over WinRM ($($_.Exception.Message)). Restart it from the hypervisor or console."
            Write-ScriptLog -Text "${TargetName}: $($Row.Reason)" -Level WARN
            continue
        }

        $Target.BootBefore = ConvertFrom-BootText -Text ([string]$State.BootUtc)
        $UptimeText = Format-Elapsed -Duration ((Get-UtcNow) - $Target.BootBefore)
        $Row.BootBefore = $Target.BootBefore.ToString('yyyy-MM-dd HH:mm:ss') + 'Z'
        $Row.UsersBefore = [string]$State.Users
        $Row.SessionsBefore = [string]$State.SessionCount
        $Row.LogonScreensBefore = [string]$State.LogonUiCount
        $Row.ShareGateOpen = if ([int]$State.ShareGateCount -gt 0) { [string]$State.ShareGateOwners } else { 'No' }
        $Row.PendingReboot = if ($State.PendingReboot) { [string]$State.PendingReboot } else { 'No' }

        Write-ScriptLog -Text "${TargetName}: up $UptimeText (boot $($Row.BootBefore)), sessions $($State.SessionCount), sign-in screens $($State.LogonUiCount), signed-in $($State.UserCount)$(if ($State.Users) { " ($($State.Users))" }), ShareGate $($Row.ShareGateOpen), installer jobs $($State.InstallerCount), pending reboot $($Row.PendingReboot)" -Level INFO

        if ($Target.IsLocal -and -not $IncludeLocal) {
            $Row.Outcome = 'Skipped'
            $Row.Reason = 'LocalComputer: this computer runs the script. Add -IncludeLocal to restart it last.'
            Write-ScriptLog -Text "${TargetName}: skipped - $($Row.Reason)" -Level WARN
            continue
        }

        $Blockers = [System.Collections.Generic.List[string]]::new()
        if ([int]$State.ShareGateCount -gt 0) {
            $Blockers.Add("ShareGate open ($($State.ShareGateOwners))")
        }
        if ([int]$State.InstallerCount -gt 0) {
            $Blockers.Add("$($State.InstallerCount) Windows Installer job(s) running")
        }

        if ($Blockers.Count -gt 0 -and -not $Force) {
            $Row.Outcome = 'Skipped'
            $Row.Reason = "InUse: $($Blockers -join '; '). Confirm with the users, then rerun with -Force."
            Write-ScriptLog -Text "${TargetName}: skipped - $($Row.Reason)" -Level WARN
            continue
        }

        if ($Blockers.Count -gt 0) {
            Write-ScriptLog -Text "${TargetName}: -Force set, restarting despite: $($Blockers -join '; ')" -Level WARN
        }

        $Planned.Add($Target)
    }

    $RemotePlanned = @($Planned | Where-Object { -not $_.IsLocal })
    $LocalPlanned = @($Planned | Where-Object { $_.IsLocal })

    if ($Planned.Count -eq 0) {
        Write-ScriptLog -Text 'Nothing to restart.' -Level WARN
    }
    else {
        $UserTotal = 0
        foreach ($PlannedTarget in $Planned) {
            if ($PlannedTarget.Row.UsersBefore) {
                $UserTotal += @($PlannedTarget.Row.UsersBefore -split '; ').Count
            }
        }

        $PlanNames = @($RemotePlanned | ForEach-Object { $_.ComputerName })
        if ($LocalPlanned.Count -gt 0) {
            $PlanNames += "$($LocalPlanned[0].ComputerName) (this computer, last)"
        }

        $TargetText = "$($Planned.Count) server(s): $($PlanNames -join ', ')"
        $ActionText = "Force restart in $DelaySeconds s (applications closed without saving, $UserTotal signed-in user session(s) ended)"

        if ($PSCmdlet.ShouldProcess($TargetText, $ActionText)) {
            # ----------------------------------------------------------
            # Start the restarts (remote servers)
            # ----------------------------------------------------------
            $Waiting = [System.Collections.Generic.List[object]]::new()

            foreach ($Target in $RemotePlanned) {
                try {
                    $Start = Invoke-TargetBlock -Target $Target -ScriptBlock $RestartBlock -ArgumentList @($DelaySeconds, $Message)
                }
                catch {
                    $Target.Row.Outcome = 'Failed'
                    $Target.Row.Reason = "RestartRequestFailed: $($_.Exception.Message)"
                    Write-ScriptLog -Text "$($Target.ComputerName): $($Target.Row.Reason)" -Level ERROR
                    continue
                }

                $Target.Initiated = Get-UtcNow
                $ExitCode = [int]$Start.ExitCode

                if ($ExitCode -eq 0) {
                    Write-ScriptLog -Text "$($Target.ComputerName): restart requested (shutdown.exe /r /f /t $DelaySeconds)." -Level INFO
                }
                elseif ($ExitCode -eq 1190 -or $ExitCode -eq 1115) {
                    Write-ScriptLog -Text "$($Target.ComputerName): a shutdown is already scheduled or in progress (exit $ExitCode); waiting for it." -Level WARN
                }
                else {
                    $Target.Row.Outcome = 'Failed'
                    $Target.Row.Reason = "RestartRequestFailed: shutdown.exe exit $ExitCode $($Start.StdErr)".Trim()
                    Write-ScriptLog -Text "$($Target.ComputerName): $($Target.Row.Reason)" -Level ERROR
                    continue
                }

                $Waiting.Add($Target)
            }

            # ----------------------------------------------------------
            # Wait, escalate, verify
            # ----------------------------------------------------------
            if ($Waiting.Count -gt 0) {
                Write-ScriptLog -Text "Waiting for $($Waiting.Count) server(s) to restart (up to $WaitTimeoutMinutes min each, check every $PollIntervalSeconds s)." -Level INFO
            }

            while (@($Waiting | Where-Object { -not $_.Done }).Count -gt 0) {
                Wait-PollInterval -Seconds $PollIntervalSeconds
                $Now = Get-UtcNow

                foreach ($Target in @($Waiting | Where-Object { -not $_.Done })) {
                    $SinceStart = $Now - $Target.Initiated
                    $Probe = $null

                    try {
                        $Probe = Invoke-TargetBlock -Target $Target -ScriptBlock $ProbeBlock
                    }
                    catch {
                        if (-not $Target.SeenDown) {
                            Write-ScriptLog -Text "$($Target.ComputerName): down (no WinRM answer) after $(Format-Elapsed -Duration $SinceStart)." -Level INFO
                        }
                        $Target.SeenDown = $true
                    }

                    if ($null -ne $Probe) {
                        $BootNow = ConvertFrom-BootText -Text ([string]$Probe.BootUtc)

                        if ($BootNow -gt $Target.BootBefore) {
                            $Target.Done = $true
                            $Target.Row.Outcome = 'Restarted'
                            $Target.Row.BootAfter = $BootNow.ToString('yyyy-MM-dd HH:mm:ss') + 'Z'
                            $Target.Row.Elapsed = Format-Elapsed -Duration $SinceStart
                            $Target.Row.SessionsAfter = [string]$Probe.SessionCount
                            $Target.Row.RemoteDesktopService = [string]$Probe.TermService
                            $Target.Row.Escalated = $Target.Escalated
                            $Target.Row.Reason = "Back after $($Target.Row.Elapsed); new boot $($Target.Row.BootAfter)$(if ($Target.Escalated) { ' (after Restart-Computer -Force)' })"
                            $Level = if ([string]$Probe.TermService -eq 'Running') { 'SUCCESS' } else { 'WARN' }
                            Write-ScriptLog -Text "$($Target.ComputerName): restarted. $($Target.Row.Reason); sessions $($Probe.SessionCount), Remote Desktop Services $($Probe.TermService)." -Level $Level
                            continue
                        }

                        $Overdue = $SinceStart.TotalSeconds -gt ($Target.DelayUsed + $EscalateAfterSeconds)

                        if ($Overdue -and -not $Target.Escalated) {
                            Write-ScriptLog -Text "$($Target.ComputerName): still up $(Format-Elapsed -Duration $SinceStart) after the request; escalating with Restart-Computer -Force." -Level WARN
                            try {
                                $null = Invoke-TargetBlock -Target $Target -ScriptBlock $ForceRestartBlock
                            }
                            catch {
                                Write-ScriptLog -Text "$($Target.ComputerName): Restart-Computer -Force returned: $($_.Exception.Message) (expected if the connection dropped as it went down)." -Level WARN
                            }
                            $Target.Escalated = $true
                            $Target.EscalatedAt = $Now
                            continue
                        }

                        if ($Target.Escalated -and ($Now - $Target.EscalatedAt).TotalSeconds -gt $EscalateAfterSeconds) {
                            $Target.Done = $true
                            $Target.Row.Outcome = 'Failed'
                            $Target.Row.Escalated = $true
                            $Target.Row.Elapsed = Format-Elapsed -Duration $SinceStart
                            $Target.Row.Reason = "StillUp: same boot time $(Format-Elapsed -Duration $SinceStart) after the request, even after Restart-Computer -Force. Restart it from the hypervisor or console."
                            Write-ScriptLog -Text "$($Target.ComputerName): $($Target.Row.Reason)" -Level ERROR
                            continue
                        }
                    }

                    if ($SinceStart.TotalMinutes -gt $WaitTimeoutMinutes) {
                        $Target.Done = $true
                        $Target.Row.Outcome = 'Failed'
                        $Target.Row.Escalated = $Target.Escalated
                        $Target.Row.Elapsed = Format-Elapsed -Duration $SinceStart
                        $Target.Row.Reason = if ($Target.SeenDown) {
                            "NotBack: went down but WinRM has not answered for $WaitTimeoutMinutes min. Check the console or hypervisor."
                        }
                        else {
                            "NoResponse: no confirmed restart within $WaitTimeoutMinutes min. Check the console or hypervisor."
                        }
                        Write-ScriptLog -Text "$($Target.ComputerName): $($Target.Row.Reason)" -Level ERROR
                    }
                }
            }

            if ($LocalPlanned.Count -gt 0) {
                $LocalRestart = $LocalPlanned[0]
                $LocalRestart.DelayUsed = [math]::Max($DelaySeconds, 60)
                $LocalRestart.Row.Outcome = 'Scheduled'
                $LocalRestart.Row.Reason = "This computer restarts in $($LocalRestart.DelayUsed) s, after this report. Verify it after it comes back."
            }
        }
        else {
            foreach ($Target in $Planned) {
                $Target.Row.Outcome = if ($WhatIfPreference) { 'WhatIf' } else { 'Declined' }
                $Target.Row.Reason = if ($WhatIfPreference) {
                    "Would force restart$(if ($Target.IsLocal) { ' last (this computer)' })."
                }
                else {
                    'Not confirmed.'
                }
            }
        }
    }
}
catch {
    Write-ScriptLog -Text "Run stopped: $($_.Exception.Message)" -Level ERROR
    throw
}
finally {
    # ------------------------------------------------------------------
    # Results and summary (written before any local restart)
    # ------------------------------------------------------------------
    if ($Results.Count -gt 0) {
        $Results | Export-Csv -LiteralPath $ResultCsvPath -Encoding UTF8 -WhatIf:$false
        Write-ScriptLog -Text "Results: $ResultCsvPath" -Level INFO
    }

    $Groups = @($Results | Group-Object -Property Outcome | Sort-Object -Property Name | ForEach-Object { "$($_.Name) $($_.Count)" })
    $RunEndTime = Get-Date
    Write-ScriptLog -Text "Summary: $($Groups -join ', ')" -Level INFO
    Write-ScriptLog -Text "Finished: $(Get-RunClockText -Moment $RunEndTime -ReportZone $ReportZone); elapsed $(Format-Elapsed -Duration ($RunEndTime - $RunStartTime))" -Level INFO
    Write-ScriptLog -Text "Log: $script:LogPath" -Level INFO

    if ($TranscriptStarted -and $null -eq $LocalRestart) {
        $null = Stop-Transcript -WhatIf:$false
    }
}

$Results

# ----------------------------------------------------------------------
# Local computer last
# ----------------------------------------------------------------------
if ($null -ne $LocalRestart) {
    try {
        $LocalStart = Invoke-TargetBlock -Target $LocalRestart -ScriptBlock $RestartBlock -ArgumentList @($LocalRestart.DelayUsed, $Message)
        if ([int]$LocalStart.ExitCode -eq 0 -or [int]$LocalStart.ExitCode -eq 1190) {
            Write-ScriptLog -Text "$($LocalRestart.ComputerName): this computer restarts in $($LocalRestart.DelayUsed) s (exit $($LocalStart.ExitCode))." -Level WARN
        }
        else {
            Write-ScriptLog -Text "$($LocalRestart.ComputerName): local restart request failed, shutdown.exe exit $($LocalStart.ExitCode) $($LocalStart.StdErr)" -Level ERROR
        }
    }
    finally {
        if ($TranscriptStarted) {
            $null = Stop-Transcript -WhatIf:$false
        }
    }
}

# End of Script
