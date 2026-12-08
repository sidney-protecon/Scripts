#Requires -Version 7.0
<#
.SYNOPSIS
    Captures screenshots of every monitor plus an activity log, for timesheet evidence.

.DESCRIPTION
    Takes a screenshot of each monitor every -IntervalSeconds and writes a per-day activity
    log (active app, window title, idle/locked state) into <root>\yyyy-MM-dd.

    Primary and fallback locations:
      - Captures go to -OutputRoot (primary, e.g. an external drive) whenever that folder is
        present and writable. It is checked before every capture.
      - When it is not (drive unplugged, asleep, letter changed), captures go to
        -FallbackRoot (default: <OneDrive - ProteconTech>\Pictures\Screenshots).
      - As soon as the primary is back, everything captured in the fallback is copied to the
        primary (screenshots by name, activity rows merged into the day's activity.csv in time
        order), verified, and moved to <FallbackRoot>\_synced\yyyy-MM-dd as a second copy.
        New captures go to the primary again.
      - The primary root folder is created once (first run while its drive is present).
        After that it is never re-created, so a different drive that takes the same letter is
        treated as "primary not available" instead of silently receiving screenshots.

    Modes:
      (default)   Manual session: runs now until -Until / -Hours, -Stop, or Ctrl+C.
                  Use it for weekends and after hours. Add -Background to run hidden.
      -Scheduled  Used by the scheduled task: captures on -Days between -StartTime and
                  -EndTime only; exits outside that window. With -ExtendWhileActive it keeps
                  going after -EndTime while you are active (stops after -IdleMinutes idle).
      -Install    Registers the "Protecon Work Capture" scheduled task (weekly at -StartTime on
                  -Days, at logon, and on unlock). Install from the script's final folder:
                  the task runs the script from the path it was installed from.
      -Uninstall  Removes the scheduled task. Screenshots are never deleted.
      -Stop       Stops any running capture (scheduled or manual) within a few seconds.
      -Status     Shows the task, both locations, files waiting to sync, and today's counts.
      -Sync       Copies waiting fallback captures to the primary now (a running capture also
                  does this by itself at its next tick).
      -Once       Takes one capture now and exits (for testing).

    Behaviour:
      - Idle (no keyboard/mouse for -IdleMinutes) or locked: no screenshot, only a log row.
      - A screen that has not changed since the last capture is not saved again.
      - Only one capture runs at a time (a second start exits).
      - Logs and the stop flag live in %LOCALAPPDATA%\ProteconWorkCapture, so they work
        whichever location is in use. All rows and log lines carry date and time.

.PARAMETER OutputRoot
    Primary root. Default D:\Pictures\Screenshots. Day folders are yyyy-MM-dd; files are
    HHmmss_S<n>.jpg (S1 = first screen); one activity.csv per day.

.PARAMETER FallbackRoot
    Used while the primary is unavailable. Default
    <OneDrive for work folder>\Pictures\Screenshots
    (C:\Users\<you>\OneDrive - ProteconTech\Pictures\Screenshots).

.PARAMETER IntervalSeconds
    Seconds between captures. Default 300 (5 minutes). Minimum 30.

.PARAMETER IdleMinutes
    Minutes without input before a tick counts as Idle. Default 10.

.PARAMETER Format
    Jpeg (default, small) or Png (lossless, about 5-10x larger).

.PARAMETER JpegQuality
    JPEG quality 30-100. Default 75.

.PARAMETER Until
    Manual session end, as a time ("23:00", rolls to tomorrow if already past) or date/time.

.PARAMETER Hours
    Manual session length in hours (alternative to -Until). With neither, the session runs
    until -Stop or Ctrl+C, capped at 16 hours.

.PARAMETER Background
    Manual session only: start it hidden in the background and return immediately.

.PARAMETER StartTime
    Scheduled window start (HH:mm). Default 08:00.

.PARAMETER EndTime
    Scheduled window end (HH:mm). Default 17:00.

.PARAMETER Days
    Scheduled days. Default Monday-Friday.

.PARAMETER ExtendWhileActive
    Scheduled mode: keep capturing after -EndTime while you are active (until -IdleMinutes of
    idle, at the latest 23:59). Saved into the task by -Install.

.PARAMETER PwshPath
    -Install only: pwsh.exe to run. Default: the pwsh on PATH.

.PARAMETER Version
    Prints the script version and exits.

.EXAMPLE
    & "$HOME\OneDrive - ProteconTech\Documents\Scripts\WorkCapture\Start-WorkCapture.ps1" -Once
    One test capture now.

.EXAMPLE
    & "$HOME\OneDrive - ProteconTech\Documents\Scripts\WorkCapture\Start-WorkCapture.ps1" -Install
    Weekday 8:00-17:00 captures from now on.

.EXAMPLE
    & "$HOME\OneDrive - ProteconTech\Documents\Scripts\WorkCapture\Start-WorkCapture.ps1" -Until 22:00 -Background
    Weekend or after-hours session until 10 PM, hidden.

.NOTES
    Script      : Start-WorkCapture.ps1
    Version     : 1.1.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Updated     : 2026-12-01
    Requires    : PowerShell 7+ on Windows (System.Windows.Forms / System.Drawing).
    History     : 1.1.0 primary/fallback locations with automatic sync-back; -Sync; logs and
                  stop flag moved to %LOCALAPPDATA%\ProteconWorkCapture.
                  1.0.0 first release.
#>
[CmdletBinding(DefaultParameterSetName = 'Run', SupportsShouldProcess = $true)]
param(
    [Parameter(ParameterSetName = 'Run')]
    [Parameter(ParameterSetName = 'Install')]
    [Parameter(ParameterSetName = 'Uninstall')]
    [Parameter(ParameterSetName = 'Stop')]
    [Parameter(ParameterSetName = 'Status')]
    [Parameter(ParameterSetName = 'Sync')]
    [ValidateNotNullOrEmpty()]
    [string]$OutputRoot = 'D:\Pictures\Screenshots',

    [Parameter(ParameterSetName = 'Run')]
    [Parameter(ParameterSetName = 'Install')]
    [Parameter(ParameterSetName = 'Status')]
    [Parameter(ParameterSetName = 'Sync')]
    [string]$FallbackRoot,

    [Parameter(ParameterSetName = 'Run')]
    [Parameter(ParameterSetName = 'Install')]
    [ValidateRange(30, 3600)]
    [int]$IntervalSeconds = 300,

    [Parameter(ParameterSetName = 'Run')]
    [Parameter(ParameterSetName = 'Install')]
    [ValidateRange(1, 240)]
    [int]$IdleMinutes = 10,

    [Parameter(ParameterSetName = 'Run')]
    [Parameter(ParameterSetName = 'Install')]
    [ValidateSet('Jpeg', 'Png')]
    [string]$Format = 'Jpeg',

    [Parameter(ParameterSetName = 'Run')]
    [Parameter(ParameterSetName = 'Install')]
    [ValidateRange(30, 100)]
    [int]$JpegQuality = 75,

    [Parameter(ParameterSetName = 'Run')]
    [string]$Until,

    [Parameter(ParameterSetName = 'Run')]
    [ValidateRange(0.1, 24)]
    [double]$Hours,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$Background,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$Once,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$Scheduled,

    [Parameter(ParameterSetName = 'Run')]
    [Parameter(ParameterSetName = 'Install')]
    [ValidatePattern('^([01]\d|2[0-3]):[0-5]\d$')]
    [string]$StartTime = '08:00',

    [Parameter(ParameterSetName = 'Run')]
    [Parameter(ParameterSetName = 'Install')]
    [ValidatePattern('^([01]\d|2[0-3]):[0-5]\d$')]
    [string]$EndTime = '17:00',

    [Parameter(ParameterSetName = 'Run')]
    [Parameter(ParameterSetName = 'Install')]
    [string[]]$Days = @('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday'),

    [Parameter(ParameterSetName = 'Run')]
    [Parameter(ParameterSetName = 'Install')]
    [switch]$ExtendWhileActive,

    [Parameter(ParameterSetName = 'Install', Mandatory = $true)]
    [switch]$Install,

    [Parameter(ParameterSetName = 'Install')]
    [string]$PwshPath,

    [Parameter(ParameterSetName = 'Uninstall', Mandatory = $true)]
    [switch]$Uninstall,

    [Parameter(ParameterSetName = 'Stop', Mandatory = $true)]
    [switch]$Stop,

    [Parameter(ParameterSetName = 'Status', Mandatory = $true)]
    [switch]$Status,

    [Parameter(ParameterSetName = 'Sync', Mandatory = $true)]
    [switch]$Sync,

    [Parameter(ParameterSetName = 'Version', Mandatory = $true)]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$ScriptVersion = '1.1.0'
$TaskName      = 'Protecon Work Capture'
$MutexName     = 'Local\ProteconWorkCapture'
$DayPattern    = '^\d{4}-\d{2}-\d{2}$'

if ($PSCmdlet.ParameterSetName -eq 'Version') {
    Write-Output "Start-WorkCapture v$ScriptVersion"
    return
}

if (-not $IsWindows) {
    throw 'Start-WorkCapture runs on Windows only.'
}

# -Days arrives as one comma-separated string when passed through -File (scheduled task).
# Parse each name on its own: casting "Monday,Tuesday" straight to DayOfWeek would OR the values.
$Days = [System.DayOfWeek[]]@(
    $Days -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ } | ForEach-Object {
        $d = [System.DayOfWeek]0
        if (-not [Enum]::TryParse([System.DayOfWeek], $_, $true, [ref]$d) -or "$_" -match '^\d+$') {
            throw "-Days: '$_' is not a day name (use Monday..Sunday)."
        }
        $d
    } | Select-Object -Unique
)
if ($Days.Count -eq 0) { throw '-Days: at least one day is required.' }

#region Paths ------------------------------------------------------------------------------

function Get-FullPath {
    param([string]$Path)
    return [System.IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables($Path)).TrimEnd('\')
}

$StateDir = Join-Path $env:LOCALAPPDATA 'ProteconWorkCapture'
$LogDir   = Join-Path $StateDir 'logs'
$StopFile = Join-Path $StateDir 'stop.flag'
$InitFile = Join-Path $StateDir 'primary-initialized.txt'
foreach ($d in @($StateDir, $LogDir)) {
    if (-not (Test-Path -LiteralPath $d)) { $null = New-Item -ItemType Directory -Path $d -Force -WhatIf:$false }
}

$PrimaryRoot = Get-FullPath $OutputRoot
if (-not $FallbackRoot) {
    $oneDrive = if ($env:OneDriveCommercial) { $env:OneDriveCommercial } else { Join-Path $HOME 'OneDrive - ProteconTech' }
    $FallbackRoot = Join-Path $oneDrive 'Pictures\Screenshots'
}
$FallbackRoot = Get-FullPath $FallbackRoot
if ($PrimaryRoot -eq $FallbackRoot) { throw '-OutputRoot and -FallbackRoot must be different folders.' }
if (-not (Test-Path -LiteralPath $FallbackRoot)) { $null = New-Item -ItemType Directory -Path $FallbackRoot -Force -WhatIf:$false }
$FallbackRoot = (Resolve-Path -LiteralPath $FallbackRoot).ProviderPath

# Create the primary root once, the first time its drive is present. Never again afterwards:
# a missing folder later means "not the right drive / not connected", so the fallback is used.
if (-not (Test-Path -LiteralPath $InitFile)) {
    $qualifier = Split-Path -Path $PrimaryRoot -Qualifier -ErrorAction SilentlyContinue
    if ($qualifier -and (Test-Path -LiteralPath "$qualifier\")) {
        try {
            if (-not (Test-Path -LiteralPath $PrimaryRoot)) { $null = New-Item -ItemType Directory -Path $PrimaryRoot -Force -WhatIf:$false }
            Set-Content -LiteralPath $InitFile -Value ('{0}  {1}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $PrimaryRoot) -WhatIf:$false
        } catch {
            Write-Warning "Could not create the primary folder '$PrimaryRoot': $($_.Exception.Message)"
        }
    }
}

#endregion

#region Helpers ----------------------------------------------------------------------------

# Keraunos locked pattern: retry file writes 50 times at 500 ms. A missing drive or folder is
# not a lock, so it fails at once (the caller then falls back).
function Invoke-LockedWrite {
    param([scriptblock]$Action, [string]$What)
    for ($i = 1; $i -le 50; $i++) {
        try { & $Action; return $true }
        catch [System.IO.DirectoryNotFoundException], [System.IO.DriveNotFoundException] {
            Write-Verbose "No folder for $What : $($_.Exception.Message)"
            return $false
        }
        catch [System.IO.IOException] {
            if ($i -eq 50) { Write-Warning "Could not write $What after 50 attempts: $($_.Exception.Message)"; return $false }
            Start-Sleep -Milliseconds 500
        }
        catch [System.UnauthorizedAccessException] {
            Write-Verbose "Access denied for $What : $($_.Exception.Message)"
            return $false
        }
    }
    return $false
}

function Write-CaptureLog {
    param([string]$Message, [ValidateSet('INFO', 'WARN', 'ERROR')][string]$Level = 'INFO')
    $now  = Get-Date
    $line = '{0} [{1}] {2}' -f $now.ToString('yyyy-MM-dd HH:mm:ss'), $Level, $Message
    $file = Join-Path $LogDir ('WorkCapture-{0}.log' -f $now.ToString('yyyyMMdd'))
    $null = Invoke-LockedWrite -What $file -Action { [System.IO.File]::AppendAllText($file, $line + [Environment]::NewLine) }
    if ($Level -eq 'ERROR') { Write-Warning $Message } else { Write-Verbose $line }
    if (-not $Scheduled) { Write-Host $line }
}

function ConvertTo-CsvField {
    param([AllowNull()][object]$Value)
    $s = if ($null -eq $Value) { '' } else { [string]$Value }
    $s = $s -replace '[\r\n]+', ' '
    if ($s -match '[",]') { $s = '"' + ($s -replace '"', '""') + '"' }
    return $s
}

$ActivityColumns = 'Timestamp', 'Time', 'State', 'IdleSeconds', 'Process', 'WindowTitle', 'Screens', 'Saved', 'Unchanged', 'Files', 'Location', 'Session'

function Write-ActivityRow {
    param([string]$Root, [datetime]$When, [hashtable]$Row)
    $dayDir = Join-Path $Root $When.ToString('yyyy-MM-dd')
    try {
        if (-not (Test-Path -LiteralPath $dayDir)) { $null = New-Item -ItemType Directory -Path $dayDir -Force -WhatIf:$false }
    } catch { return $false }
    $file = Join-Path $dayDir 'activity.csv'
    $text = ''
    if (-not (Test-Path -LiteralPath $file)) { $text = ($ActivityColumns -join ',') + [Environment]::NewLine }
    $text += (($ActivityColumns | ForEach-Object { ConvertTo-CsvField $Row[$_] }) -join ',') + [Environment]::NewLine
    return (Invoke-LockedWrite -What $file -Action { [System.IO.File]::AppendAllText($file, $text, [System.Text.UTF8Encoding]::new($false)) })
}

function Get-TodayAt {
    param([string]$HHmm, [datetime]$Day = (Get-Date))
    $ts = [TimeSpan]::ParseExact($HHmm, 'hh\:mm', [Globalization.CultureInfo]::InvariantCulture)
    return $Day.Date.Add($ts)
}

function Test-CaptureRunning {
    $m = $null
    if ([System.Threading.Mutex]::TryOpenExisting($MutexName, [ref]$m)) { $m.Dispose(); return $true }
    return $false
}

#endregion

#region Primary / fallback -----------------------------------------------------------------

function Test-PrimaryAvailable {
    # Present (folder already exists) and writable. Never creates the root itself.
    try {
        if (-not (Test-Path -LiteralPath $PrimaryRoot -PathType Container)) { return $false }
        $probe = Join-Path $PrimaryRoot '.workcapture-probe'
        [System.IO.File]::WriteAllText($probe, (Get-Date).ToString('o'))
        return $true
    } catch {
        return $false
    }
}

function Get-PendingDayFolders {
    return @(Get-ChildItem -LiteralPath $FallbackRoot -Directory -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match $DayPattern -and (Get-ChildItem -LiteralPath $_.FullName -File -ErrorAction SilentlyContinue) } |
        Sort-Object Name)
}

function Merge-ActivityCsv {
    param([string]$Source, [string]$Target)
    $rows = [System.Collections.Generic.List[object]]::new()
    if (Test-Path -LiteralPath $Target) { foreach ($r in @(Import-Csv -LiteralPath $Target)) { $rows.Add($r) } }
    foreach ($r in @(Import-Csv -LiteralPath $Source)) { $rows.Add($r) }
    # Normalise columns (older files may lack Location) and keep one row per tick, in time order.
    $merged = $rows | ForEach-Object {
        $r = $_; $o = [ordered]@{}
        foreach ($c in $ActivityColumns) { $o[$c] = if ($r.PSObject.Properties[$c]) { $r.$c } else { '' } }
        [pscustomobject]$o
    } | Sort-Object -Property Timestamp -Unique
    $tmp = "$Target.merge.tmp"
    $merged | Export-Csv -LiteralPath $tmp -NoTypeInformation -Encoding utf8NoBOM -WhatIf:$false
    Move-Item -LiteralPath $tmp -Destination $Target -Force -WhatIf:$false
}

function Sync-FallbackToPrimary {
    # Copies fallback captures to the primary, verifies them, then moves the fallback copies to
    # <FallbackRoot>\_synced\<day>. Stops at the first error (e.g. drive pulled) and leaves the
    # rest waiting for the next attempt.
    $pending = @(Get-PendingDayFolders)
    if ($pending.Count -eq 0) { return 0 }
    $copied = 0
    try {
        foreach ($day in $pending) {
            $dstDay    = Join-Path $PrimaryRoot $day.Name
            $syncedDay = Join-Path (Join-Path $FallbackRoot '_synced') $day.Name
            foreach ($dir in @($dstDay, $syncedDay)) {
                if (-not (Test-Path -LiteralPath $dir)) { $null = New-Item -ItemType Directory -Path $dir -Force -WhatIf:$false }
            }
            foreach ($f in @(Get-ChildItem -LiteralPath $day.FullName -File | Where-Object Name -ne 'activity.csv')) {
                $dst = Join-Path $dstDay $f.Name
                $existing = Get-Item -LiteralPath $dst -ErrorAction SilentlyContinue
                if (-not $existing -or $existing.Length -ne $f.Length) {
                    Copy-Item -LiteralPath $f.FullName -Destination $dst -Force -WhatIf:$false
                    if ((Get-Item -LiteralPath $dst).Length -ne $f.Length) { throw "Size check failed for $dst" }
                }
                Move-Item -LiteralPath $f.FullName -Destination (Join-Path $syncedDay $f.Name) -Force -WhatIf:$false
                $copied++
            }
            $act = Join-Path $day.FullName 'activity.csv'
            if (Test-Path -LiteralPath $act) {
                Merge-ActivityCsv -Source $act -Target (Join-Path $dstDay 'activity.csv')
                Move-Item -LiteralPath $act -Destination (Join-Path $syncedDay ('activity-merged-{0}.csv' -f (Get-Date).ToString('HHmmss'))) -Force -WhatIf:$false
                $copied++
            }
            if (-not (Get-ChildItem -LiteralPath $day.FullName -Force)) { Remove-Item -LiteralPath $day.FullName -Force -WhatIf:$false }
        }
        Write-CaptureLog ('Synced {0} file(s) from fallback to primary ({1} day folder(s)).' -f $copied, $pending.Count)
    } catch {
        Write-CaptureLog ('Sync to primary stopped after {0} file(s): {1}. The rest stays in the fallback and is retried.' -f $copied, $_.Exception.Message) 'WARN'
    }
    return $copied
}

$script:PrimaryState = $null   # $true / $false once known; used to log switches

function Get-ActiveRoot {
    $ok = Test-PrimaryAvailable
    if ($ok -ne $script:PrimaryState) {
        if ($ok) { Write-CaptureLog "Primary location available: $PrimaryRoot" }
        else     { Write-CaptureLog "Primary location not available; using fallback: $FallbackRoot" 'WARN' }
        $script:PrimaryState = $ok
    }
    if ($ok) {
        $null = Sync-FallbackToPrimary
        return $PrimaryRoot
    }
    return $FallbackRoot
}

#endregion

#region Stop / Status / Sync / Uninstall ---------------------------------------------------

if ($PSCmdlet.ParameterSetName -eq 'Stop') {
    Set-Content -LiteralPath $StopFile -Value (Get-Date).ToString('o') -WhatIf:$false
    Write-Output ('{0}  Stop requested. A running capture exits within about 5 seconds.' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'))
    return
}

if ($PSCmdlet.ParameterSetName -eq 'Status') {
    $now  = Get-Date
    $task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    $primaryOk = Test-PrimaryAvailable
    $pending = @(Get-PendingDayFolders)
    $pendingFiles = @($pending | ForEach-Object { Get-ChildItem -LiteralPath $_.FullName -File }).Count
    Write-Output ('Start-WorkCapture v{0} | {1}' -f $ScriptVersion, $now.ToString('yyyy-MM-dd HH:mm:ss'))
    Write-Output ('  Primary          : {0} ({1})' -f $PrimaryRoot, $(if ($primaryOk) { 'available' } else { 'NOT available' }))
    Write-Output ('  Fallback         : {0}' -f $FallbackRoot)
    Write-Output ('  Waiting to sync  : {0} file(s) in {1} day folder(s)' -f $pendingFiles, $pending.Count)
    if ($task) {
        $info = $task | Get-ScheduledTaskInfo
        Write-Output ('  Scheduled task   : {0} ({1}); last run {2}; next run {3}' -f $TaskName, $task.State, $info.LastRunTime, $info.NextRunTime)
    } else {
        Write-Output '  Scheduled task   : not installed'
    }
    Write-Output ('  Capture running  : {0}' -f (Test-CaptureRunning))
    Write-Output ('  Logs             : {0}' -f $LogDir)
    $rows = @()
    foreach ($r in @($PrimaryRoot, $FallbackRoot)) {
        $f = Join-Path (Join-Path $r $now.ToString('yyyy-MM-dd')) 'activity.csv'
        if (Test-Path -LiteralPath $f) { $rows += @(Import-Csv -LiteralPath $f) }
    }
    if ($rows.Count) {
        $rows = @($rows | Sort-Object Timestamp)
        $byState = $rows | Group-Object State | ForEach-Object { '{0} {1}' -f $_.Name, $_.Count }
        Write-Output ('  Today            : {0} ticks ({1}), {2} to {3}' -f $rows.Count, ($byState -join ', '), $rows[0].Time, $rows[-1].Time)
    } else {
        Write-Output '  Today            : no captures yet'
    }
    return
}

if ($PSCmdlet.ParameterSetName -eq 'Sync') {
    if (Test-CaptureRunning) {
        Write-Output 'A capture is running; it syncs the fallback by itself at its next tick (within one interval).'
        return
    }
    if (-not (Test-PrimaryAvailable)) {
        Write-Output ('{0}  Primary {1} is not available; nothing synced.' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $PrimaryRoot)
        return
    }
    $n = Sync-FallbackToPrimary
    Write-Output ('{0}  Synced {1} file(s) to {2}.' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $n, $PrimaryRoot)
    return
}

if ($PSCmdlet.ParameterSetName -eq 'Uninstall') {
    $task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    if (-not $task) { Write-Output "Scheduled task '$TaskName' is not installed."; return }
    if ($PSCmdlet.ShouldProcess($TaskName, 'Unregister scheduled task (screenshots are kept)')) {
        if (Test-CaptureRunning) { Set-Content -LiteralPath $StopFile -Value (Get-Date).ToString('o') -WhatIf:$false }
        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
        Write-Output ('{0}  Removed scheduled task "{1}". Screenshots are kept.' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $TaskName)
    }
    return
}

#endregion

#region Install ----------------------------------------------------------------------------

if ($PSCmdlet.ParameterSetName -eq 'Install') {
    if (-not $PwshPath) {
        $cmd = Get-Command pwsh.exe -ErrorAction SilentlyContinue
        $PwshPath = if ($cmd) { $cmd.Source } else { Join-Path $PSHOME 'pwsh.exe' }
    }
    $PwshPath   = (Resolve-Path -LiteralPath $PwshPath).ProviderPath
    $scriptPath = (Resolve-Path -LiteralPath $PSCommandPath).ProviderPath
    $user       = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name

    $runArgs = @(
        '-NoProfile', '-NonInteractive', '-WindowStyle', 'Hidden', '-ExecutionPolicy', 'Bypass',
        '-File', ('"{0}"' -f $scriptPath), '-Scheduled',
        '-OutputRoot', ('"{0}"' -f $PrimaryRoot),
        '-FallbackRoot', ('"{0}"' -f $FallbackRoot),
        '-IntervalSeconds', $IntervalSeconds, '-IdleMinutes', $IdleMinutes,
        '-Format', $Format, '-JpegQuality', $JpegQuality,
        '-StartTime', $StartTime, '-EndTime', $EndTime,
        '-Days', ($Days -join ',')
    )
    if ($ExtendWhileActive) { $runArgs += '-ExtendWhileActive' }

    # conhost --headless keeps the window fully hidden even when Windows Terminal is the default console.
    $conhost = Join-Path $env:SystemRoot 'System32\conhost.exe'
    if (Test-Path -LiteralPath $conhost) {
        $action = New-ScheduledTaskAction -Execute $conhost -Argument ('--headless "{0}" {1}' -f $PwshPath, ($runArgs -join ' '))
    } else {
        $action = New-ScheduledTaskAction -Execute $PwshPath -Argument ($runArgs -join ' ')
    }

    $triggers = @(
        New-ScheduledTaskTrigger -Weekly -DaysOfWeek $Days -At (Get-TodayAt $StartTime)
        New-ScheduledTaskTrigger -AtLogOn -User $user
    )
    try {
        $cls = Get-CimClass -Namespace 'ROOT\Microsoft\Windows\TaskScheduler' -ClassName 'MSFT_TaskSessionStateChangeTrigger'
        $unlock = New-CimInstance -CimClass $cls -ClientOnly
        $unlock.StateChange = 8   # TASK_SESSION_UNLOCK
        $unlock.UserId      = $user
        $unlock.Enabled     = $true
        $triggers += $unlock
    } catch {
        Write-Warning "Unlock trigger not added ($($_.Exception.Message)); weekly and logon triggers still apply."
    }

    $settings  = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -StartWhenAvailable `
                    -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
                    -ExecutionTimeLimit (New-TimeSpan -Hours 18)
    $principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited
    $desc      = "Start-WorkCapture v${ScriptVersion}: screenshots + activity log to $PrimaryRoot (fallback $FallbackRoot), $($Days -join '/') $StartTime-$EndTime. Remove with -Uninstall."

    if ($PSCmdlet.ShouldProcess($TaskName, "Register scheduled task for $user")) {
        $null = Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $triggers `
                    -Settings $settings -Principal $principal -Description $desc -Force
        Write-Output ('{0}  Installed scheduled task "{1}" for {2}.' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $TaskName, $user)
        Write-Output ('  Script   : {0}' -f $scriptPath)
        Write-Output ('  Window   : {0} {1}-{2}{3}' -f ($Days -join '/'), $StartTime, $EndTime, $(if ($ExtendWhileActive) { ' (continues after hours while active)' } else { '' }))
        Write-Output ('  Every    : {0} s, {1}, idle after {2} min' -f $IntervalSeconds, $Format, $IdleMinutes)
        Write-Output ('  Primary  : {0} ({1})' -f $PrimaryRoot, $(if (Test-PrimaryAvailable) { 'available' } else { 'NOT available now; fallback in use until it is' }))
        Write-Output ('  Fallback : {0}' -f $FallbackRoot)
        Write-Output '  Starts   : at the window start, at logon and on unlock (inside the window only).'
        $nowT = Get-Date
        if ($Days -contains $nowT.DayOfWeek -and $nowT -ge (Get-TodayAt $StartTime) -and $nowT -lt (Get-TodayAt $EndTime)) {
            Start-ScheduledTask -TaskName $TaskName
            Write-Output '  Inside the window now: task started.'
        }
    }
    return
}

#endregion

#region Run: background launcher -----------------------------------------------------------

if ($Background) {
    $pw = Join-Path $PSHOME 'pwsh.exe'
    $argList = [System.Collections.Generic.List[string]]::new()
    $argList.AddRange([string[]]@('-NoProfile', '-NonInteractive', '-WindowStyle', 'Hidden', '-File', ('"{0}"' -f $PSCommandPath)))
    foreach ($k in $PSBoundParameters.Keys) {
        if ($k -in 'Background', 'Verbose', 'Debug', 'WhatIf', 'Confirm', 'OutputRoot', 'FallbackRoot', 'Days') { continue }
        $v = $PSBoundParameters[$k]
        if ($v -is [switch]) { if ($v.IsPresent) { $argList.Add("-$k") } }
        else { $argList.Add("-$k"); $argList.Add(('"{0}"' -f $v)) }
    }
    $argList.AddRange([string[]]@('-OutputRoot', ('"{0}"' -f $PrimaryRoot), '-FallbackRoot', ('"{0}"' -f $FallbackRoot), '-Days', ($Days -join ',')))
    $conhost = Join-Path $env:SystemRoot 'System32\conhost.exe'
    if (Test-Path -LiteralPath $conhost) {
        $p = Start-Process -FilePath $conhost -ArgumentList (@('--headless', ('"{0}"' -f $pw)) + $argList) -PassThru -WindowStyle Hidden
    } else {
        $p = Start-Process -FilePath $pw -ArgumentList $argList -PassThru -WindowStyle Hidden
    }
    Write-Output ('{0}  Background capture started (process {1}). Stop it with -Stop; check it with -Status.' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $p.Id)
    return
}

#endregion

#region Run: native helpers ----------------------------------------------------------------

if (-not ('WorkCaptureNative' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
public static class WorkCaptureNative {
    [StructLayout(LayoutKind.Sequential)]
    private struct LASTINPUTINFO { public uint cbSize; public uint dwTime; }
    [DllImport("user32.dll")] private static extern bool GetLastInputInfo(ref LASTINPUTINFO plii);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetWindowText(IntPtr hWnd, StringBuilder text, int count);
    [DllImport("user32.dll")] private static extern int GetWindowTextLength(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
    [DllImport("user32.dll")] private static extern bool SetProcessDpiAwarenessContext(IntPtr value);
    [DllImport("user32.dll")] private static extern bool SetProcessDPIAware();
    public static void MakeDpiAware() {
        try { if (!SetProcessDpiAwarenessContext(new IntPtr(-4))) { SetProcessDPIAware(); } }
        catch { try { SetProcessDPIAware(); } catch { } }
    }
    public static uint IdleSeconds() {
        LASTINPUTINFO l = new LASTINPUTINFO();
        l.cbSize = (uint)Marshal.SizeOf(typeof(LASTINPUTINFO));
        if (!GetLastInputInfo(ref l)) { return 0; }
        return unchecked((uint)Environment.TickCount - l.dwTime) / 1000;
    }
    public static string WindowTitle(IntPtr hWnd) {
        int n = GetWindowTextLength(hWnd);
        if (n <= 0) { return ""; }
        StringBuilder sb = new StringBuilder(n + 1);
        GetWindowText(hWnd, sb, sb.Capacity);
        return sb.ToString();
    }
}
'@
}
# Physical pixels on scaled monitors; must happen before the screen list is read.
[WorkCaptureNative]::MakeDpiAware()
Add-Type -AssemblyName System.Windows.Forms, System.Drawing

$JpegCodec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object MimeType -eq 'image/jpeg' | Select-Object -First 1
$LastHash  = @{}

function Get-ForegroundInfo {
    $h = [WorkCaptureNative]::GetForegroundWindow()
    if ($h -eq [IntPtr]::Zero) { return @{ Process = ''; Title = '' } }
    $procId = [uint32]0
    $null = [WorkCaptureNative]::GetWindowThreadProcessId($h, [ref]$procId)
    $name = ''
    try { $name = (Get-Process -Id $procId -ErrorAction Stop).ProcessName } catch { $name = "pid $procId" }
    return @{ Process = $name; Title = [WorkCaptureNative]::WindowTitle($h) }
}

function Get-ScreenImages {
    # Returns one encoded image per screen: @{ Key = 'S1'; Bytes = byte[]; Hash = '...' }
    $screens = [System.Windows.Forms.Screen]::AllScreens
    $out = [System.Collections.Generic.List[hashtable]]::new()
    for ($i = 0; $i -lt $screens.Count; $i++) {
        $b = $screens[$i].Bounds
        $bmp = [System.Drawing.Bitmap]::new($b.Width, $b.Height)
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        $ms = [System.IO.MemoryStream]::new()
        try {
            $g.CopyFromScreen($b.Location, [System.Drawing.Point]::Empty, $b.Size)
            if ($Format -eq 'Png') {
                $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
            } else {
                $ep = [System.Drawing.Imaging.EncoderParameters]::new(1)
                $ep.Param[0] = [System.Drawing.Imaging.EncoderParameter]::new([System.Drawing.Imaging.Encoder]::Quality, [long]$JpegQuality)
                $bmp.Save($ms, $JpegCodec, $ep)
                $ep.Dispose()
            }
            $bytes = $ms.ToArray()
            $out.Add(@{ Key = "S$($i + 1)"; Bytes = $bytes; Hash = [Convert]::ToHexString([System.Security.Cryptography.SHA256]::HashData($bytes)) })
        } finally {
            $ms.Dispose(); $g.Dispose(); $bmp.Dispose()
        }
    }
    return , $out
}

function Save-ScreenImages {
    # Writes the changed images to <Root>\<day>. Returns $null if any write failed (caller falls back).
    param([string]$Root, [datetime]$When, $Images)
    $dayDir = Join-Path $Root $When.ToString('yyyy-MM-dd')
    try {
        if (-not (Test-Path -LiteralPath $dayDir)) { $null = New-Item -ItemType Directory -Path $dayDir -Force -WhatIf:$false }
    } catch { return $null }
    $ext = if ($Format -eq 'Png') { 'png' } else { 'jpg' }
    $saved = [System.Collections.Generic.List[string]]::new()
    $unchanged = 0
    foreach ($img in $Images) {
        if ($LastHash[$img.Key] -eq $img.Hash) { $unchanged++; continue }
        $name = '{0}_{1}.{2}' -f $When.ToString('HHmmss'), $img.Key, $ext
        $path = Join-Path $dayDir $name
        $bytes = $img.Bytes
        if (-not (Invoke-LockedWrite -What $path -Action { [System.IO.File]::WriteAllBytes($path, $bytes) })) { return $null }
        $saved.Add($name)
    }
    # Remember hashes only once every image is safely written.
    foreach ($img in $Images) { $LastHash[$img.Key] = $img.Hash }
    return @{ Saved = $saved; Unchanged = $unchanged }
}

function Invoke-CaptureTick {
    param([string]$Session)
    $now  = Get-Date
    $root = Get-ActiveRoot
    $idle = [WorkCaptureNative]::IdleSeconds()
    $locked = [bool](Get-Process -Name LogonUI -ErrorAction SilentlyContinue)
    $row = @{
        Timestamp = $now.ToString('yyyy-MM-ddTHH:mm:sszzz'); Time = $now.ToString('HH:mm:ss')
        IdleSeconds = $idle; Session = $Session; Screens = ''; Saved = 0; Unchanged = 0; Files = ''
        Process = ''; WindowTitle = ''; State = ''
    }
    if ($locked) {
        $row.State = 'Locked'
    } elseif ($idle -ge ($IdleMinutes * 60)) {
        $row.State = 'Idle'
    } else {
        $fg = Get-ForegroundInfo
        $row.Process = $fg.Process; $row.WindowTitle = $fg.Title
        $images = $null
        try {
            $images = Get-ScreenImages
        } catch {
            # The desktop is unavailable while locked or on the secure desktop (UAC prompt).
            $row.State = 'Unavailable'
            Write-CaptureLog "Capture failed: $($_.Exception.Message)" 'WARN'
        }
        if ($images) {
            $r = Save-ScreenImages -Root $root -When $now -Images $images
            if (-not $r -and $root -eq $PrimaryRoot) {
                Write-CaptureLog 'Write to primary failed; switching to fallback.' 'WARN'
                $script:PrimaryState = $false
                $root = $FallbackRoot
                $r = Save-ScreenImages -Root $root -When $now -Images $images
            }
            if ($r) {
                $row.State = 'Active'; $row.Screens = $images.Count; $row.Saved = $r.Saved.Count
                $row.Unchanged = $r.Unchanged; $row.Files = ($r.Saved -join ';')
            } else {
                $row.State = 'WriteFailed'
                Write-CaptureLog "Could not save screenshots to $root." 'ERROR'
            }
        }
    }
    $row.Location = if ($root -eq $PrimaryRoot) { 'Primary' } else { 'Fallback' }
    if (-not (Write-ActivityRow -Root $root -When $now -Row $row)) {
        if ($root -eq $PrimaryRoot) {
            $script:PrimaryState = $false
            $row.Location = 'Fallback'
            $null = Write-ActivityRow -Root $FallbackRoot -When $now -Row $row
        } else {
            Write-CaptureLog "Could not write the activity row to $root." 'ERROR'
        }
    }
    return $row
}

function Wait-Until {
    param([datetime]$Target)
    while ((Get-Date) -lt $Target) {
        if (Test-Path -LiteralPath $StopFile) { return $false }
        $left = ($Target - (Get-Date)).TotalMilliseconds
        Start-Sleep -Milliseconds ([int][Math]::Max(100, [Math]::Min(5000, $left)))
    }
    return -not (Test-Path -LiteralPath $StopFile)
}

#endregion

#region Run --------------------------------------------------------------------------------

$mutex = [System.Threading.Mutex]::new($false, $MutexName)
$owned = $false
try {
    try { $owned = $mutex.WaitOne(0) } catch [System.Threading.AbandonedMutexException] { $owned = $true }
    if (-not $owned) {
        if (-not $Scheduled) { Write-Output 'A capture is already running. Use -Stop to end it or -Status to check it.' }
        return
    }

    if ($Once) {
        $r = Invoke-CaptureTick -Session 'Test'
        $where = if ($r.Location -eq 'Primary') { $PrimaryRoot } else { $FallbackRoot }
        Write-Output ('{0}  {1}: {2} screen(s), {3} saved to {4} ({5})' -f $r.Timestamp, $r.State, $r.Screens, $r.Saved, (Join-Path $where (Get-Date).ToString('yyyy-MM-dd')), $r.Location)
        if ($r.Files) { Write-Output ('  Files : {0}' -f $r.Files) }
        Write-Output ('  Active: {0} | {1}' -f $r.Process, $r.WindowTitle)
        return
    }

    if (Test-Path -LiteralPath $StopFile) { Remove-Item -LiteralPath $StopFile -Force -WhatIf:$false }

    $now = Get-Date
    $hardCap = $now.Date.AddDays(1).AddMinutes(-1)   # 23:59 today, for after-hours extension
    if ($Scheduled) {
        $session = 'Scheduled'
        if ($Days -notcontains $now.DayOfWeek) { Write-CaptureLog "Not a capture day ($($now.DayOfWeek)); exiting."; return }
        $winStart = Get-TodayAt $StartTime
        $stopAt   = Get-TodayAt $EndTime
        if ($now -ge $stopAt -and -not $ExtendWhileActive) { Write-CaptureLog "After $EndTime; exiting."; return }
        if ($now -lt $winStart) {
            Write-CaptureLog "Waiting for $StartTime."
            if (-not (Wait-Until $winStart)) { Write-CaptureLog 'Stop requested before start.'; return }
        }
    } else {
        $session = 'Manual'
        if ($Until) {
            $stopAt = [datetime]::Parse($Until, [Globalization.CultureInfo]::CurrentCulture)
            if ($Until -match '^\d{1,2}:\d{2}$' -and $stopAt -le $now) { $stopAt = $stopAt.AddDays(1) }
            if ($stopAt -le $now) { throw "-Until '$Until' is in the past." }
        } elseif ($PSBoundParameters.ContainsKey('Hours')) {
            $stopAt = $now.AddHours($Hours)
        } else {
            $stopAt = $now.AddHours(16)
        }
    }

    Write-CaptureLog ("Start-WorkCapture v{0} {1} session started: every {2} s, {3}, idle after {4} min, until {5}{6}; primary {7}; fallback {8}" -f `
        $ScriptVersion, $session, $IntervalSeconds, $Format, $IdleMinutes, $stopAt.ToString('yyyy-MM-dd HH:mm'),
        $(if ($Scheduled -and $ExtendWhileActive) { ' (then while active)' } else { '' }), $PrimaryRoot, $FallbackRoot)

    $ticks = 0; $saved = 0
    while ($true) {
        if (Test-Path -LiteralPath $StopFile) { Write-CaptureLog 'Stop requested.'; break }
        $now = Get-Date
        if ($now -ge $stopAt) {
            $extend = $Scheduled -and $ExtendWhileActive -and $now -lt $hardCap -and
                      ([WorkCaptureNative]::IdleSeconds() -lt ($IdleMinutes * 60))
            if (-not $extend) { Write-CaptureLog 'End of session window.'; break }
        }
        $tickStart = Get-Date
        try {
            $r = Invoke-CaptureTick -Session $(if ($now -ge $stopAt) { "$session-AfterHours" } else { $session })
            $ticks++; $saved += $r.Saved
        } catch {
            Write-CaptureLog "Tick failed: $($_.Exception.Message)" 'ERROR'
        }
        if (-not (Wait-Until $tickStart.AddSeconds($IntervalSeconds))) { Write-CaptureLog 'Stop requested.'; break }
    }
    # Final attempt so a session that ends right after the drive returns leaves nothing behind.
    if (Test-PrimaryAvailable) { $null = Sync-FallbackToPrimary }
    Write-CaptureLog ("Session ended: {0} ticks, {1} screenshots saved." -f $ticks, $saved)
}
finally {
    if ($owned) { $mutex.ReleaseMutex() }
    $mutex.Dispose()
}

#endregion

# End of Script
