#Requires -Version 5.1

<#
.SYNOPSIS
    Registers a Scheduled Task on this machine (normally the orchestration server) that runs
    Collect-KeraunosFullMatchMap.ps1 on a schedule.

.DESCRIPTION
    Creates (or replaces, with -Force) a Scheduled Task that launches
    Collect-KeraunosFullMatchMap.ps1 on a recurring basis, so the merged Keraunos FullMatchMap
    stays current without anyone collecting and merging the server exports by hand.

    The task runs as -RunAsUser so it can reach the other servers over WinRM with the DPAPI-
    encrypted credentials stored under that account's profile (DPAPI files only decrypt for the
    same user on the same machine). You are prompted once for that account's password, which
    Task Scheduler needs to register a task that runs whether or not the user is signed in; the
    password is not stored by this script.

    Two trigger styles (pick one):
      -DailyAt '06:00'          runs once a day at the given time (default)
      -RepeatIntervalHours 4    runs every N hours, indefinitely, starting 5 minutes after
                                registration

    Read-before-write: an existing task of the same name is left alone unless -Force is given.
    After registering, the task is read back and its account, program and arguments are checked.
    Supports -WhatIf (no password prompt, nothing changed).

.PARAMETER TaskName
    Name of the Scheduled Task. Default: Keraunos-FullMatchMap-Merge

.PARAMETER ScriptPath
    Path to Collect-KeraunosFullMatchMap.ps1 on this machine.
    Default: C:\Scripts\Collect-KeraunosFullMatchMap.ps1

.PARAMETER DailyAt
    Time of day (HH:mm, 24-hour) to run once daily. Mutually exclusive with -RepeatIntervalHours.

.PARAMETER RepeatIntervalHours
    Runs every N hours (1-24), indefinitely, starting 5 minutes after registration. Mutually
    exclusive with -DailyAt.

.PARAMETER RunAsUser
    Account the task runs as (DOMAIN\user). Must be the account whose profile holds the stored
    WinRM credentials the collection script uses. Default: Accounts.TaskRunAsAccount from
    -ProfilePath; required when no profile value exists.

.PARAMETER Shell
    Which PowerShell the task starts: WindowsPowerShell (default,
    %SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe) or PowerShell7 (pwsh.exe found on
    this machine).

.PARAMETER Force
    Replaces an existing task of the same name instead of stopping.

.PARAMETER ProfilePath
    Optional client profile (.psd1, profile format 1) that supplies Accounts.TaskRunAsAccount.
    A parameter on the command line wins over the profile.

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    .\Register-KeraunosMergeScheduledTask.ps1 -RunAsUser 'CONTOSO\svc05' -RepeatIntervalHours 4 -WhatIf

    Shows what would be registered; no password prompt and no change.

.EXAMPLE
    .\Register-KeraunosMergeScheduledTask.ps1 -ProfilePath 'C:\Data\Contoso\ClientProfile.psd1' -DailyAt '06:00' -Force

.NOTES
    Version     : 1.1.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 or PowerShell 7 (ScheduledTasks module; run elevated to
                  register)

    Run on the machine that should run the collection, elevated, as an account allowed to
    register tasks that run as -RunAsUser. Exit codes: 0 registered (or -WhatIf), 1 failed or
    verification mismatch, 2 input or prerequisite error (script missing, task exists without
    -Force, not elevated).

    Changelog
    1.1.0 (2026-12-09) Made client-neutral (ProteconCorp, LLC IP; name kept): no client account in
                       help or defaults; -RunAsUser from the parameter or a client profile
                       (Accounts.TaskRunAsAccount), required otherwise; project line removed. Bug
                       fixes: the program path was $PSHOME\powershell.exe, which does not exist when
                       the script is run from PowerShell 7 (new -Shell picks Windows PowerShell or
                       pwsh explicitly); -RepeatIntervalHours used a [TimeSpan]::MaxValue duration
                       that Windows Server 2016 and later reject, now left out (Task Scheduler then
                       repeats indefinitely). -WhatIf/-Confirm on the replace and register steps (no
                       password prompt under -WhatIf), task read back and checked after registering,
                       administrator check with a clear message instead of #Requires
                       -RunAsAdministrator (so -Version and -WhatIf work unelevated), exit codes,
                       strict mode, -Version/-v, Write-Information/Write-Warning instead of
                       Write-Host, labelled attribution block.
    1.0.0              Initial release.
#>

[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Daily')]
param(
    [Parameter(ParameterSetName = 'Daily')]
    [Parameter(ParameterSetName = 'Interval')]
    [ValidateNotNullOrEmpty()]
    [string]$TaskName = 'Keraunos-FullMatchMap-Merge',

    [Parameter(ParameterSetName = 'Daily')]
    [Parameter(ParameterSetName = 'Interval')]
    [ValidateNotNullOrEmpty()]
    [string]$ScriptPath = 'C:\Scripts\Collect-KeraunosFullMatchMap.ps1',

    [Parameter(ParameterSetName = 'Daily')]
    [ValidatePattern('^([01]\d|2[0-3]):[0-5]\d$')]
    [string]$DailyAt = '06:00',

    [Parameter(Mandatory, ParameterSetName = 'Interval')]
    [ValidateRange(1, 24)]
    [int]$RepeatIntervalHours,

    [Parameter(ParameterSetName = 'Daily')]
    [Parameter(ParameterSetName = 'Interval')]
    [string]$RunAsUser,

    [Parameter(ParameterSetName = 'Daily')]
    [Parameter(ParameterSetName = 'Interval')]
    [ValidateSet('WindowsPowerShell', 'PowerShell7')]
    [string]$Shell = 'WindowsPowerShell',

    [Parameter(ParameterSetName = 'Daily')]
    [Parameter(ParameterSetName = 'Interval')]
    [switch]$Force,

    [Parameter(ParameterSetName = 'Daily')]
    [Parameter(ParameterSetName = 'Interval')]
    [string]$ProfilePath,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (-not $PSBoundParameters.ContainsKey('InformationAction')) { $InformationPreference = 'Continue' }

$ScriptName = 'Register-KeraunosMergeScheduledTask'
$ScriptVersion = '1.1.0'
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

function Test-PTCCElevated {
    if (-not $IsWindowsHost) { return $false }
    $identity = [System.Security.Principal.WindowsIdentity]::GetCurrent()
    return ([System.Security.Principal.WindowsPrincipal]::new($identity)).IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
}

$IsWindowsHost = ($PSVersionTable.PSEdition -eq 'Desktop') -or ((Test-Path -LiteralPath Variable:IsWindows) -and $IsWindows)

Write-PTCCLog -Message "$ScriptName v$ScriptVersion starting"

# --- Settings ---
$clientProfile = $null
if ($ProfilePath) { $clientProfile = Import-PTCCClientProfile -Path $ProfilePath }
if (-not $RunAsUser) {
    $RunAsUser = [string](Get-PTCCProfileValue -ClientProfile $clientProfile -Name 'Accounts.TaskRunAsAccount' -Required -ParameterName 'RunAsUser')
}

# --- Prerequisites ---
if (-not (Test-Path -LiteralPath $ScriptPath -PathType Leaf)) {
    Write-PTCCLog -Message "ScriptPath not found on this machine: $ScriptPath" -Level ERROR
    Write-PTCCLog -Message 'Copy Collect-KeraunosFullMatchMap.ps1 (and the scripts it calls) to that path first, or pass -ScriptPath.' -Level ERROR
    exit 2
}
if (-not $WhatIfPreference -and -not (Test-PTCCElevated)) {
    Write-PTCCLog -Message 'Registering a task that runs as another account needs an elevated PowerShell (Run as administrator). -WhatIf works without elevation.' -Level ERROR
    exit 2
}

if ($Shell -eq 'PowerShell7') {
    $pwshCommand = Get-Command -Name pwsh -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $pwshCommand) {
        Write-PTCCLog -Message 'PowerShell 7 (pwsh.exe) not found on this machine. Install it or use -Shell WindowsPowerShell.' -Level ERROR
        exit 2
    }
    $psExe = [string]$pwshCommand.Source
}
else {
    $psExe = '{0}\System32\WindowsPowerShell\v1.0\powershell.exe' -f $env:SystemRoot.TrimEnd('\')
}
$argList = "-NoProfile -ExecutionPolicy Bypass -File `"$ScriptPath`""
Write-PTCCLog -Message "Task program: $psExe $argList"

# --- Current state ---
$existing = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
if ($existing -and -not $Force) {
    Write-PTCCLog -Message "A task named '$TaskName' already exists. Re-run with -Force to replace it." -Level ERROR
    exit 2
}

# --- Build the task definition ---
$action = New-ScheduledTaskAction -Execute $psExe -Argument $argList
if ($PSCmdlet.ParameterSetName -eq 'Daily') {
    $runAt = [datetime]::ParseExact($DailyAt, 'HH:mm', [System.Globalization.CultureInfo]::InvariantCulture)
    $trigger = New-ScheduledTaskTrigger -Daily -At $runAt
    Write-PTCCLog -Message "Trigger: daily at $DailyAt"
}
else {
    # No -RepetitionDuration: Windows Server 2016 and later reject [TimeSpan]::MaxValue, and an
    # omitted duration repeats indefinitely.
    $trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(5) -RepetitionInterval (New-TimeSpan -Hours $RepeatIntervalHours)
    Write-PTCCLog -Message "Trigger: every $RepeatIntervalHours hour(s), starting in 5 minutes, indefinitely"
}
$principal = New-ScheduledTaskPrincipal -UserId $RunAsUser -LogonType Password -RunLevel Highest
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Hours 2) -MultipleInstances IgnoreNew
$task = New-ScheduledTask -Action $action -Trigger $trigger -Principal $principal -Settings $settings -Description 'Collects each migration server''s local Keraunos FullMatchMap CSV over WinRM and merges them into one current MAIN file. See Collect-KeraunosFullMatchMap.ps1.'

$verb = if ($existing) { 'Replace' } else { 'Register' }
if (-not $PSCmdlet.ShouldProcess("Scheduled task '$TaskName' (runs as $RunAsUser)", $verb)) {
    Write-PTCCLog -Message "WhatIf: task '$TaskName' would be $(if ($existing) { 'replaced' } else { 'registered' }); nothing changed."
    exit 0
}

# --- Register ---
try {
    Write-PTCCLog -Message "Task will run as $RunAsUser -- enter that account's password to register it."
    $runAsCred = Get-Credential -UserName $RunAsUser -Message "Password for $RunAsUser (used only to register the task; the task uses the account's own stored credentials at run time)"
    if (-not $runAsCred) { throw 'No credential entered.' }

    if ($existing) {
        Write-PTCCLog -Message "Removing existing task '$TaskName' (-Force)." -Level WARN
        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
    }
    $null = Register-ScheduledTask -TaskName $TaskName -InputObject $task -User $RunAsUser -Password $runAsCred.GetNetworkCredential().Password
}
catch {
    Write-PTCCLog -Message "Registering '$TaskName' failed: $($_.Exception.Message)" -Level ERROR
    exit 1
}

# --- Verify ---
$registered = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
$problems = New-Object -TypeName System.Collections.Generic.List[string]
if (-not $registered) { $problems.Add('task not found after registering') }
else {
    $registeredUser = [string]$registered.Principal.UserId
    if ($registeredUser -ne $RunAsUser -and $registeredUser -ne ($RunAsUser -replace '^.*\\', '')) { $problems.Add("runs as '$registeredUser', expected '$RunAsUser'") }
    $registeredAction = @($registered.Actions)[0]
    if ([string]$registeredAction.Execute -ne $psExe) { $problems.Add("program '$($registeredAction.Execute)', expected '$psExe'") }
    if ([string]$registeredAction.Arguments -ne $argList) { $problems.Add('arguments differ from the expected command line') }
}
if ($problems.Count -gt 0) {
    Write-PTCCLog -Message "Task '$TaskName' verification failed: $($problems -join '; ')" -Level ERROR
    exit 1
}

Write-PTCCLog -Message "Task '$TaskName' registered and verified (runs as $RunAsUser)." -Level SUCCESS
Write-PTCCLog -Message "Test run now:     Start-ScheduledTask -TaskName '$TaskName'"
Write-PTCCLog -Message "Check the result: Get-ScheduledTaskInfo -TaskName '$TaskName'"
Write-PTCCLog -Message "$ScriptName v$ScriptVersion complete."
exit 0

# End of Script
