#Requires -Version 5.1
<#
.SYNOPSIS
    Incrementally harvests ShareGate migration session logs and exports them to CSV.

.DESCRIPTION
    Pulls migration session
    history from the ShareGate Migrate PowerShell module (Find-CopySessions) and writes
    it to disk (Export-Report) as CSV, one export file per run.

    It is designed to run locally, under a specific Windows identity, on each migration
    server.
    ShareGate's session history is local to the machine/profile that ran the copy jobs,
    so running this script under each service account naturally scopes each account's
    own sessions. Different accounts on the same or different servers cannot see or
    re-export each other's sessions, so running this independently under multiple
    accounts (e.g. a colleague's separate account bundle) cannot duplicate or corrupt
    another account's exported history.

    State tracking:
      A small JSON state file (per computer + account, unless overridden) records the
      end of the last successfully-exported time window and the Session IDs already
      exported. Re-running the script only pulls sessions newer than the last watermark,
      so scheduling it (e.g. as a daily task) is safe to repeat and will not produce
      duplicate exports of the same sessions.

    Output naming:
      Files are named "<yyyy-MM-dd>_<ComputerName>_<HHmm>.csv", the same pattern ShareGate's
      own exported reports use. If a file
      with that exact name already exists, a numeric suffix is appended rather than
      silently overwriting it.

    Format:
      CSV is the default and recommended format. ShareGate's "All Columns" report can
      grow extremely large (multi-GB) once version history, permissions detail, and
      per-item property templates are included -- CSV is dramatically faster and safer
      to parse downstream (for example by a migration tracker update script) than the
      equivalent XLSX, and does not carry Excel formatting/style overhead. XLSX is
      supported for cases where a human needs to open the file directly in Excel.

.PARAMETER OutputFolder
    Folder to write exported report files to. Created if it does not exist.
    Default: "$HOME\Documents\Migration\ShareGateSessionLogs"

.PARAMETER StateFilePath
    Path to the JSON state file used for incremental/idempotent exports.
    Default: "<OutputFolder>\_state\<ComputerName>_<UserName>.state.json"

.PARAMETER Since
    Explicit start of the export window. Overrides the state file watermark for this run.
    If omitted, the watermark from the state file is used, or -InitialLookbackDays if this
    is the first run for this computer/account.

.PARAMETER To
    Explicit end of the export window. Default: current time.

.PARAMETER InitialLookbackDays
    Number of days to look back on the very first run (no prior state file). Default: 30.

.PARAMETER Format
    'Csv' (default, recommended) or 'Excel'.

.PARAMETER DefaultColumnsOnly
    Passes -DefaultColumns to Export-Report, producing a smaller report with ShareGate's
    default column set instead of every available column. Reduces file size and parse
    time; loses some low-level detail (e.g. throttling statistics, raw property
    templates). Off by default to preserve maximum downstream detail.

.PARAMETER MinSessionsToExport
    Skip writing a report file if fewer than this many new sessions were found (default 1,
    i.e. always export if there is at least one new session). Useful to avoid generating
    near-empty files on a tight schedule; the state watermark still advances either way.

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.PARAMETER WhatIf
    Reports what would be exported (session count, date range, destination file) without
    calling Export-Report or writing the state file.

.EXAMPLE
    .\Export-PTCCShareGateSessionLogs.ps1

    Run under a migration service account's interactive or scheduled-task session. Pulls
    all sessions since the last run (or the last 30 days on first run) and writes one CSV
    to $HOME\Documents\Migration\ShareGateSessionLogs.

.EXAMPLE
    .\Export-PTCCShareGateSessionLogs.ps1 -Since '2026-08-01' -To '2026-08-31' -WhatIf

    Preview how many sessions fall in an explicit window without exporting or updating state.

.EXAMPLE
    .\Export-PTCCShareGateSessionLogs.ps1 -OutputFolder '\\SERVER01\MigrationLogs\svc05' -DefaultColumnsOnly

    Export to a central UNC share with the smaller default column set.

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 (the ShareGate Migrate module does not load in PowerShell 7)
    Requires    : ShareGate Migrate PowerShell module, installed and licensed on this machine.
                  This script does not install or license ShareGate.

    Changelog
    2.0.0 (2026-12-09) Renamed from Export-ShareGateSessionLogs.ps1 (ProteconCorp, LLC naming);
                       client server name removed from the help example; -Version/-v; start-up
                       check that the shell is Windows PowerShell 5.1 (Desktop) before the ShareGate
                       module is loaded; start time in the banner; labelled attribution block.
                       Export behaviour unchanged.
    1.0.0              Initial version. Incremental, idempotent session-log harvesting via
                       Find-CopySessions / Export-Report, per-account state tracking, CSV-first
                       output, collision-safe filenames.
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter()]
    [string]$OutputFolder = (Join-Path $HOME 'Documents\Migration\ShareGateSessionLogs'),

    [Parameter()]
    [string]$StateFilePath,

    [Parameter()]
    [Nullable[datetime]]$Since,

    [Parameter()]
    [datetime]$To = (Get-Date),

    [Parameter()]
    [ValidateRange(1, 3650)]
    [int]$InitialLookbackDays = 30,

    [Parameter()]
    [ValidateSet('Csv', 'Excel')]
    [string]$Format = 'Csv',

    [Parameter()]
    [switch]$DefaultColumnsOnly,

    [Parameter()]
    [ValidateRange(0, [int]::MaxValue)]
    [int]$MinSessionsToExport = 1,

    [Parameter()]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$ScriptName = 'Export-PTCCShareGateSessionLogs'
$ScriptVersion = '2.0.0'
if ($Version) {
    Write-Output "$ScriptName $ScriptVersion"
    return
}
if ($PSVersionTable.PSEdition -ne 'Desktop') {
    throw "$ScriptName needs Windows PowerShell 5.1 (the ShareGate module does not load in PowerShell $($PSVersionTable.PSVersion)). Start it with: C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe -File <path to this script>"
}

function Write-Banner {
    param([string]$Mode)
    Write-Information "======================================================" -InformationAction Continue
    Write-Information "$ScriptName v$ScriptVersion" -InformationAction Continue
    Write-Information "Started    : $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz'))" -InformationAction Continue
    Write-Information "Computer   : $env:COMPUTERNAME" -InformationAction Continue
    Write-Information "Identity   : $([System.Security.Principal.WindowsIdentity]::GetCurrent().Name)" -InformationAction Continue
    Write-Information "Mode       : $Mode" -InformationAction Continue
    Write-Information "======================================================" -InformationAction Continue
}

function Get-DefaultStateFilePath {
    param([string]$OutputFolder)
    $safeUser = ($env:USERNAME -replace '[^A-Za-z0-9_.-]', '_')
    $stateFolder = Join-Path $OutputFolder '_state'
    return (Join-Path $stateFolder "$($env:COMPUTERNAME)_$safeUser.state.json")
}

function Get-HarvestState {
    param([string]$Path)
    if (Test-Path -LiteralPath $Path) {
        try {
            $raw = Get-Content -LiteralPath $Path -Raw -ErrorAction Stop
            $state = $raw | ConvertFrom-Json -ErrorAction Stop
            return $state
        }
        catch {
            Write-Warning "State file at '$Path' could not be parsed ($($_.Exception.Message)). Treating as first run; the unreadable file is left in place for inspection."
        }
    }
    return [PSCustomObject]@{
        ComputerName       = $env:COMPUTERNAME
        UserName           = $env:USERNAME
        LastWatermarkUtc   = $null
        RecentSessionIds   = @()
        LastRunUtc         = $null
        LastRunVersion     = $null
    }
}

function Save-HarvestState {
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)]$State
    )
    $stateFolder = Split-Path -Parent $Path
    if (-not (Test-Path -LiteralPath $stateFolder)) {
        New-Item -ItemType Directory -Path $stateFolder -Force | Out-Null
    }
    $tempPath = "$Path.tmp"
    ($State | ConvertTo-Json -Depth 5) | Set-Content -LiteralPath $tempPath -Encoding UTF8 -NoNewline
    if (Test-Path -LiteralPath $Path) {
        Copy-Item -LiteralPath $Path -Destination "$Path.bak" -Force
    }
    Move-Item -LiteralPath $tempPath -Destination $Path -Force
}

function Get-UniqueOutputPath {
    param(
        [Parameter(Mandatory)][string]$Folder,
        [Parameter(Mandatory)][string]$BaseName,
        [Parameter(Mandatory)][string]$Extension
    )
    $candidate = Join-Path $Folder "$BaseName.$Extension"
    if (-not (Test-Path -LiteralPath $candidate)) {
        return $candidate
    }
    $i = 2
    do {
        $candidate = Join-Path $Folder "$BaseName-$i.$Extension"
        $i++
    } while (Test-Path -LiteralPath $candidate)
    return $candidate
}

# ---------------------------------------------------------------------------
# Preflight validation
# ---------------------------------------------------------------------------
Write-Banner -Mode $(if ($WhatIfPreference) { 'Preview (-WhatIf)' } else { 'Live export' })

if (-not (Get-Command -Name Find-CopySessions -ErrorAction SilentlyContinue) -or
    -not (Get-Command -Name Export-Report -ErrorAction SilentlyContinue)) {
    $module = Get-Module -ListAvailable -Name Sharegate -ErrorAction SilentlyContinue
    if ($module) {
        Write-Verbose "ShareGate module found but not imported. Importing..."
        Import-Module -Name Sharegate -ErrorAction Stop
    }
    else {
        throw "ShareGate Migrate PowerShell module (Find-CopySessions / Export-Report) is not available in this session. Install/license ShareGate Migrate on this machine and re-run under a session where it is loaded."
    }
}

if (-not (Test-Path -LiteralPath $OutputFolder)) {
    if ($PSCmdlet.ShouldProcess($OutputFolder, 'Create output folder')) {
        New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
    }
}

if (-not $StateFilePath) {
    $StateFilePath = Get-DefaultStateFilePath -OutputFolder $OutputFolder
}
Write-Verbose "State file: $StateFilePath"

$state = Get-HarvestState -Path $StateFilePath

# ---------------------------------------------------------------------------
# Determine effective window
# ---------------------------------------------------------------------------
if ($Since) {
    $effectiveSince = $Since
    Write-Verbose "Using explicit -Since override: $effectiveSince"
}
elseif ($state.LastWatermarkUtc) {
    $effectiveSince = ([datetime]$state.LastWatermarkUtc).ToLocalTime()
    Write-Verbose "Using state watermark: $effectiveSince"
}
else {
    $effectiveSince = (Get-Date).AddDays(-$InitialLookbackDays)
    Write-Information "No prior state found for this computer/account -- first run, looking back $InitialLookbackDays day(s) to $effectiveSince" -InformationAction Continue
}

if ($effectiveSince -ge $To) {
    Write-Warning "Computed window start ($effectiveSince) is not before window end ($To). Nothing to do."
    return
}

Write-Information "Window: $effectiveSince  ->  $To" -InformationAction Continue

# ---------------------------------------------------------------------------
# Discover sessions
# ---------------------------------------------------------------------------
Write-Progress -Activity 'ShareGate session harvest' -Status 'Querying session history (Find-CopySessions)...' -PercentComplete 10

try {
    $allSessions = @(Find-CopySessions -From $effectiveSince -To $To)
}
catch {
    throw "Find-CopySessions failed: $($_.Exception.Message)"
}

# A zero-result query is a valid outcome, not a failure. Still advance the
# watermark so the next run does not re-scan the same empty window.
if ($allSessions.Count -eq 0) {
    Write-Information "No sessions found in this window. Nothing new to export." -InformationAction Continue
    if (-not $WhatIfPreference) {
        $state.LastWatermarkUtc = $To.ToUniversalTime().ToString('o')
        $state.LastRunUtc = (Get-Date).ToUniversalTime().ToString('o')
        $state.LastRunVersion = $ScriptVersion
        Save-HarvestState -Path $StateFilePath -State $state
    }
    Write-Progress -Activity 'ShareGate session harvest' -Completed
    return
}

# Belt-and-suspenders duplicate guard: exclude any Session ID we already
# recorded as exported, in case a session's timestamp lands right on a prior
# boundary.
$alreadyExported = @($state.RecentSessionIds)
$newSessions = @($allSessions | Where-Object { $_.Id -notin $alreadyExported })
$skippedAsDuplicate = $allSessions.Count - $newSessions.Count
if ($skippedAsDuplicate -gt 0) {
    Write-Verbose "$skippedAsDuplicate session(s) in range were already exported previously and were skipped."
}

if ($newSessions.Count -eq 0) {
    Write-Information "All $($allSessions.Count) session(s) in this window were already exported previously. Nothing new to export." -InformationAction Continue
    if (-not $WhatIfPreference) {
        $state.LastWatermarkUtc = $To.ToUniversalTime().ToString('o')
        $state.LastRunUtc = (Get-Date).ToUniversalTime().ToString('o')
        $state.LastRunVersion = $ScriptVersion
        Save-HarvestState -Path $StateFilePath -State $state
    }
    Write-Progress -Activity 'ShareGate session harvest' -Completed
    return
}

Write-Information "$($newSessions.Count) new session(s) found ($skippedAsDuplicate already-exported session(s) skipped)." -InformationAction Continue

if ($newSessions.Count -lt $MinSessionsToExport) {
    Write-Information "New session count ($($newSessions.Count)) is below -MinSessionsToExport ($MinSessionsToExport). Skipping export this run; watermark NOT advanced so these sessions are picked up next time." -InformationAction Continue
    Write-Progress -Activity 'ShareGate session harvest' -Completed
    return
}

# ---------------------------------------------------------------------------
# Export
# ---------------------------------------------------------------------------
$extension = if ($Format -eq 'Csv') { 'csv' } else { 'xlsx' }
$timestamp = Get-Date
$baseName = '{0:yyyy-MM-dd}_{1}_{2:HHmm}' -f $timestamp, $env:COMPUTERNAME, $timestamp
$outputPath = Get-UniqueOutputPath -Folder $OutputFolder -BaseName $baseName -Extension $extension

Write-Progress -Activity 'ShareGate session harvest' -Status "Exporting $($newSessions.Count) session(s) to $outputPath" -PercentComplete 60

if ($PSCmdlet.ShouldProcess($outputPath, "Export-Report for $($newSessions.Count) session(s)")) {
    $exportParams = @{
        Path = $outputPath
    }
    if ($DefaultColumnsOnly) {
        $exportParams['DefaultColumns'] = $true
    }
    try {
        Export-Report $newSessions @exportParams
    }
    catch {
        throw "Export-Report failed writing '$outputPath': $($_.Exception.Message)"
    }

    if (-not (Test-Path -LiteralPath $outputPath)) {
        throw "Export-Report reported success but '$outputPath' does not exist. Treating as a failure rather than assuming the write occurred."
    }
    $fileInfo = Get-Item -LiteralPath $outputPath
    Write-Information "Exported $($newSessions.Count) session(s) -> $outputPath ($([math]::Round($fileInfo.Length / 1MB, 1)) MB)" -InformationAction Continue

    # Advance state: watermark to the requested window end, and remember this
    # batch of session IDs (capped) as a duplicate-export guard for the next run.
    $maxSessionIdsToRetain = 500
    $combinedIds = @($newSessions.Id) + @($state.RecentSessionIds)
    $state.RecentSessionIds = @($combinedIds | Select-Object -Unique -First $maxSessionIdsToRetain)
    $state.LastWatermarkUtc = $To.ToUniversalTime().ToString('o')
    $state.LastRunUtc = (Get-Date).ToUniversalTime().ToString('o')
    $state.LastRunVersion = $ScriptVersion
    Save-HarvestState -Path $StateFilePath -State $state
    Write-Verbose "State updated: $StateFilePath"
}
else {
    Write-Information "[-WhatIf] Would export $($newSessions.Count) session(s) covering $($newSessions | Measure-Object -Property StartTime -Minimum | Select-Object -ExpandProperty Minimum) through $($newSessions | Measure-Object -Property EndTime -Maximum | Select-Object -ExpandProperty Maximum) to: $outputPath" -InformationAction Continue
}

Write-Progress -Activity 'ShareGate session harvest' -Completed
Write-Information "Ended      : $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz'))" -InformationAction Continue

[PSCustomObject]@{
    ComputerName    = $env:COMPUTERNAME
    UserName        = $env:USERNAME
    WindowStart     = $effectiveSince
    WindowEnd       = $To
    SessionsFound   = $allSessions.Count
    SessionsNew     = $newSessions.Count
    SessionsSkipped = $skippedAsDuplicate
    OutputPath      = if ($WhatIfPreference) { $null } else { $outputPath }
    StateFilePath   = $StateFilePath
}

# End of Script
