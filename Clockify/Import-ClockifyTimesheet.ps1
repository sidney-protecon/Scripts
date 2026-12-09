<#
.SYNOPSIS
    Loads time blocks into Clockify from Dispatch (primary) or from the timesheet workbook's
    "Clockify Upload" CSV (backup).

.DESCRIPTION
    Two sources, one import path:

      Dispatch (default, no -Path): reads the Dispatch backup file (dispatch-backup.json, written
      from the online Dispatch log) for -FromDate..-ToDate. Each entry with a start time and a
      duration becomes one block: start = the entry's time, length = its duration, project from
      its tag (-ProjectMap), billable from its Billable field, description from its 'clockify'
      field or, if that is empty, a shortened form of its text. Entries on the same day that
      overlap (parallel chats) are laid end to end in time order, keeping every duration.
      Entries with no time, no duration, an unmapped tag, a day-frame note (id ending '-day')
      or a deleted id are not loaded; they are listed in the plan as NeedsTime, NeedsDuration,
      NeedsProject or Excluded so they can be fixed in Dispatch or entered through the CSV.

      CSV (backup, -Path): the "Clockify Upload" tab of the timesheet workbook saved as CSV, as
      in 1.0.0. Use it when the Dispatch backup cannot be read or is out of date.

    Either way the script creates one Clockify time entry per block through the Clockify REST
    API (v1).

    Safe by design:
      - Preview first: run with -WhatIf to see the full plan; nothing is changed.
      - Idempotent: a block that already exists in Clockify (same project, start, end and
        description) is skipped, so a rerun never duplicates entries.
      - Placeholder blocks (description "." by default) on the dates being loaded are only
        deleted when -RemovePlaceholders is given, after the run-level confirmation.
      - Any other existing entry that overlaps a new block is reported as a conflict and the
        block is skipped (use -AllowOverlap to create it anyway).
      - The API key is read from $env:CLOCKIFY_API_KEY or prompted as a secure string. It is
        never printed or written to disk.

    Every run writes a plan/results CSV and a transcript to -OutputFolder.

.PARAMETER Path
    Backup source. The upload CSV (the "Clockify Upload" tab saved as CSV, or Clockify_Upload_2026-11.csv).
    Columns: Date (yyyy-MM-dd), Start (HH:mm), End (HH:mm), Project (Clockify project name),
    Billable (true/false), Description. Optional: Period, Basis, Minutes.

.PARAMETER DispatchPath
    Primary source (used when -Path is not given). The Dispatch backup JSON (format
    dispatch-backup/1). Default: OneDrive Documents\Customer\ProteconTech\Dispatch\dispatch-backup.json.
    -FromDate and -ToDate are required with this source, so days already in Clockify are not
    reloaded by accident.

.PARAMETER ProjectMap
    Dispatch tag to Clockify project name, as a hashtable. Adds to or overrides the project map
    file for this run.

.PARAMETER ProjectMapPath
    Project map file (PowerShell data file) that maps Dispatch tags to Clockify project names:
    @{ ProfileFormat = 1; Projects = @{ '<Dispatch tag>' = '<Clockify project>' } }. Kept in
    ScriptData because the tags and project names name clients. Default:
    $HOME\OneDrive - ProteconTech\Documents\ScriptData\Clockify\ClockifyProjectMap.psd1.
    Built in without a file: 'ProteconTech Internal' = 'Internal Work'. A missing file is
    reported; entries with other tags are then listed as NeedsProject, not loaded.

.PARAMETER MaxDescriptionLength
    Longest description built from Dispatch text when an entry has no 'clockify' field. Default 300.

.PARAMETER PreviewInput
    Build and print the blocks from the input only: no sign-in, no Clockify calls, no changes.
    Writes the blocks to a ClockifyImport-Preview CSV.

.PARAMETER WorkspaceId
    Clockify workspace ID. Defaults to the signed-in user's active workspace.

.PARAMETER TimeZoneId
    Time zone of the Date/Start/End values. Default 'Eastern Standard Time' (handles EST/EDT).

.PARAMETER FromDate
    Only load blocks on or after this date. Required with the Dispatch source.

.PARAMETER ToDate
    Only load blocks on or before this date. Required with the Dispatch source.

.PARAMETER RemovePlaceholders
    Delete existing entries whose description equals -PlaceholderDescription on the dates
    being loaded (the day-tracking "." blocks). Without it they are kept and reported.

.PARAMETER PlaceholderDescription
    Description that marks a placeholder entry. Default '.'.

.PARAMETER AllowOverlap
    Create blocks even when another (non-placeholder) entry overlaps them.

.PARAMETER Force
    Skip the run-level confirmation prompt.

.PARAMETER OutputFolder
    Where the plan/results CSV and transcript go. Default: a ClockifyImport folder next to the
    CSV, or Documents\Timesheets\<yyyy-MM of -FromDate>\ClockifyImport for the Dispatch source.

.PARAMETER BaseUrl
    Clockify API base URL. Default https://api.clockify.me/api/v1 (regional workspaces use a
    regional host, for example https://euc1.clockify.me/api/v1).

.PARAMETER Version
    Print the script version and exit.

.EXAMPLE
    # Dispatch (primary): check the blocks built from Dispatch, no sign-in.
    .\Import-ClockifyTimesheet.ps1 -FromDate 2026-12-07 -ToDate 2026-12-07 -PreviewInput

.EXAMPLE
    # Dispatch (primary): preview against Clockify, then load.
    .\Import-ClockifyTimesheet.ps1 -FromDate 2026-12-07 -ToDate 2026-12-07 -RemovePlaceholders -WhatIf
    .\Import-ClockifyTimesheet.ps1 -FromDate 2026-12-07 -ToDate 2026-12-07 -RemovePlaceholders

.EXAMPLE
    # CSV (backup): preview only: shows what would be created, skipped and deleted. Changes nothing.
    .\Import-ClockifyTimesheet.ps1 -Path .\Clockify_Upload_2026-11.csv -RemovePlaceholders -WhatIf

.EXAMPLE
    # One day first, then everything.
    .\Import-ClockifyTimesheet.ps1 -Path .\Clockify_Upload_2026-11.csv -RemovePlaceholders -FromDate 2026-11-18 -ToDate 2026-11-18
    .\Import-ClockifyTimesheet.ps1 -Path .\Clockify_Upload_2026-11.csv -RemovePlaceholders

.EXAMPLE
    # Dispatch source, plan only (no Clockify calls), with the default project map file.
    .\Import-ClockifyTimesheet.ps1 -FromDate 2026-12-08 -ToDate 2026-12-08 -PreviewInput

.NOTES
    Script      : Import-ClockifyTimesheet.ps1
    Version     : 1.2.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written authorization from ProteconCorp, LLC.
    Updated     : 2026-12-08
    API         : Clockify REST API v1 (X-Api-Key header), https://clockify.me/developers-api

    Changelog:
      1.0.0  2026-12-01  First release: CSV import, idempotent create, placeholder removal on
                         request, overlap check, retry on 429/5xx, plan/results CSV, transcript.
      1.1.0  2026-12-07  Dispatch backup JSON as the primary source (-DispatchPath, default when
                         -Path is not given; -FromDate/-ToDate required); tag-to-project map;
                         overlapping entries laid end to end; entries that cannot be loaded are
                         listed (NeedsTime, NeedsDuration, NeedsProject, Excluded); backup age and
                         pending offline entries reported; -PreviewInput (no Clockify calls);
                         plan CSV gains Source and SourceId columns. CSV path unchanged.
                         Copyright and licence lines added.
      1.1.1  2026-12-07  PSAvoidUsingWriteHost suppressed with a justification (console report,
                         captured by the transcript); no behaviour change.
      1.2.0  2026-12-08  Client-neutral: the Dispatch tag to Clockify project map moved out of the
                         script into a project map file in ScriptData (-ProjectMapPath, default
                         ScriptData\Clockify\ClockifyProjectMap.psd1); only 'ProteconTech Internal'
                         stays built in; a missing file is reported and other tags show as
                         NeedsProject. -ProjectMap still overrides for one run. #Requires moved
                         below the help block so Get-Help shows the help.
#>
#Requires -Version 5.1
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Interactive console report; Start-Transcript records it.')]
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High', DefaultParameterSetName = 'Run')]
param(
    [Parameter(ParameterSetName = 'Run', Position = 0)]
    [string]$Path,

    [Parameter(ParameterSetName = 'Run')]
    [string]$DispatchPath = (Join-Path $HOME 'OneDrive - ProteconTech\Documents\Customer\ProteconTech\Dispatch\dispatch-backup.json'),

    [Parameter(ParameterSetName = 'Run')]
    [hashtable]$ProjectMap,

    [Parameter(ParameterSetName = 'Run')]
    [string]$ProjectMapPath = (Join-Path $HOME 'OneDrive - ProteconTech\Documents\ScriptData\Clockify\ClockifyProjectMap.psd1'),

    [Parameter(ParameterSetName = 'Run')]
    [ValidateRange(40, 2000)]
    [int]$MaxDescriptionLength = 300,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$PreviewInput,

    [Parameter(ParameterSetName = 'Run')]
    [string]$WorkspaceId,

    [Parameter(ParameterSetName = 'Run')]
    [string]$TimeZoneId = 'Eastern Standard Time',

    [Parameter(ParameterSetName = 'Run')]
    [datetime]$FromDate,

    [Parameter(ParameterSetName = 'Run')]
    [datetime]$ToDate,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$RemovePlaceholders,

    [Parameter(ParameterSetName = 'Run')]
    [string]$PlaceholderDescription = '.',

    [Parameter(ParameterSetName = 'Run')]
    [switch]$AllowOverlap,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$Force,

    [Parameter(ParameterSetName = 'Run')]
    [string]$OutputFolder,

    [Parameter(ParameterSetName = 'Run')]
    [ValidatePattern('^https?://')]
    [string]$BaseUrl = 'https://api.clockify.me/api/v1',

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$ScriptVersion = '1.2.0'
$ScriptName    = 'Import-ClockifyTimesheet'
$script:ExitCode = 0

if ($Version) {
    "$ScriptName.ps1 v$ScriptVersion"
    return
}

# ---------------------------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------------------------
function Get-PlainApiKey {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Interactive console report; Start-Transcript records it.')]
    param()
    if (-not [string]::IsNullOrWhiteSpace($env:CLOCKIFY_API_KEY)) {
        Write-Host '  API key: from $env:CLOCKIFY_API_KEY'
        return $env:CLOCKIFY_API_KEY
    }
    $secure = Read-Host -Prompt '  Clockify API key (Profile settings > API; input hidden)' -AsSecureString
    $plain = [System.Net.NetworkCredential]::new('', $secure).Password
    if ([string]::IsNullOrWhiteSpace($plain)) { throw 'No API key entered.' }
    return $plain
}

function Invoke-Clockify {
    param(
        [Parameter(Mandatory)][ValidateSet('GET', 'POST', 'DELETE')][string]$Method,
        [Parameter(Mandatory)][string]$Uri,
        [object]$Body
    )
    $headers = @{ 'X-Api-Key' = $script:ApiKey; 'Accept' = 'application/json' }
    $attempt = 0
    while ($true) {
        $attempt++
        try {
            $params = @{ Method = $Method; Uri = $Uri; Headers = $headers; ErrorAction = 'Stop' }
            if ($null -ne $Body) {
                $params.Body = ($Body | ConvertTo-Json -Depth 5 -Compress)
                $params.ContentType = 'application/json; charset=utf-8'
            }
            if ($PSVersionTable.PSVersion.Major -lt 6) { $params.UseBasicParsing = $true }
            $result = Invoke-RestMethod @params
            Start-Sleep -Milliseconds 120   # stay well under the API rate limit
            return $result
        }
        catch {
            $status = $null
            if ($_.Exception.PSObject.Properties['Response'] -and $null -ne $_.Exception.Response) {
                try { $status = [int]$_.Exception.Response.StatusCode } catch { $status = $null }
            }
            $retryable = ($status -eq 429) -or ($null -ne $status -and $status -ge 500)
            if ($retryable -and $attempt -lt 6) {
                $wait = [math]::Min(30, [math]::Pow(2, $attempt))
                Write-Warning ("  HTTP {0} on {1}; retry {2} of 5 in {3}s" -f $status, $Method, $attempt, $wait)
                Start-Sleep -Seconds $wait
                continue
            }
            $detail = $_.ErrorDetails.Message
            if ([string]::IsNullOrWhiteSpace($detail)) { $detail = $_.Exception.Message }
            throw ("Clockify {0} failed (HTTP {1}): {2}" -f $Method, $status, $detail)
        }
    }
}

function Get-ClockifyPaged {
    param([Parameter(Mandatory)][string]$Uri, [int]$PageSize = 200)
    $all = [System.Collections.Generic.List[object]]::new()
    $page = 1
    while ($true) {
        $sep = '?'
        if ($Uri.Contains('?')) { $sep = '&' }
        $batch = @(Invoke-Clockify -Method GET -Uri ("{0}{1}page={2}&page-size={3}" -f $Uri, $sep, $page, $PageSize))
        foreach ($item in $batch) { $all.Add($item) }
        if ($batch.Count -lt $PageSize) { break }
        $page++
        if ($page -gt 200) { throw "Paging stopped after 200 pages for $Uri" }
    }
    return , $all.ToArray()
}

function ConvertTo-UtcDateTime {
    param([Parameter(Mandatory)][object]$Value)
    if ($Value -is [datetime]) {
        if ($Value.Kind -eq [System.DateTimeKind]::Unspecified) {
            return [datetime]::SpecifyKind($Value, [System.DateTimeKind]::Utc)
        }
        return $Value.ToUniversalTime()
    }
    $styles = [System.Globalization.DateTimeStyles]::AssumeUniversal -bor [System.Globalization.DateTimeStyles]::AdjustToUniversal
    return [datetime]::Parse([string]$Value, [System.Globalization.CultureInfo]::InvariantCulture, $styles)
}

function Format-UtcIso {
    param([Parameter(Mandatory)][datetime]$Utc)
    return $Utc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [System.Globalization.CultureInfo]::InvariantCulture)
}

function Resolve-TimeZone {
    param([Parameter(Mandatory)][string]$Id)
    foreach ($candidate in @($Id, 'America/New_York', 'Eastern Standard Time')) {
        try { return [System.TimeZoneInfo]::FindSystemTimeZoneById($candidate) } catch { continue }
    }
    throw "Time zone '$Id' not found on this machine."
}

function Format-Hm {
    param([double]$Minutes)
    $m = [int][math]::Round($Minutes)
    return ('{0}:{1:00}' -f [math]::Floor($m / 60), ($m % 60))
}

function ConvertFrom-DispatchDuration {
    # '1:30', '0:05', '1h 36m', '9h 00m', '45m' -> minutes; anything else -> $null
    param([string]$Text)
    $t = "$Text".Trim()
    if ($t -match '^(\d{1,2}):(\d{2})$') { return ([int]$Matches[1] * 60 + [int]$Matches[2]) }
    if ($t -match '^(?:(\d{1,2})\s*h)?\s*(?:(\d{1,2})\s*m)?$' -and $t -ne '') {
        $h = 0; $m = 0
        if ($Matches[1]) { $h = [int]$Matches[1] }
        if ($Matches[2]) { $m = [int]$Matches[2] }
        return ($h * 60 + $m)
    }
    return $null
}

function ConvertFrom-DispatchTime {
    # First 'h:mm AM/PM' in the field ('7:56 AM', '~10:45 AM', '~11:45 AM (est.)', '8:00 AM-5:00 PM') -> TimeSpan; else $null
    param([string]$Text)
    if ("$Text" -match '(\d{1,2}):(\d{2})\s*([AaPp])\.?[Mm]\.?') {
        $h = [int]$Matches[1] % 12
        $m = [int]$Matches[2]
        $pm = ($Matches[3] -eq 'P' -or $Matches[3] -eq 'p')
        if ($m -gt 59 -or [int]$Matches[1] -gt 12) { return $null }
        if ($pm) { $h += 12 }
        return [timespan]::new($h, $m, 0)
    }
    return $null
}

function Get-ShortDescription {
    # Entry's 'clockify' field if present; else its text without an 'After hours.' lead,
    # cut at a sentence/clause boundary to at most -Max characters.
    param([object]$Entry, [int]$Max)
    if ($Entry.PSObject.Properties['clockify'] -and -not [string]::IsNullOrWhiteSpace($Entry.clockify)) {
        return ("$($Entry.clockify)".Trim())
    }
    $t = ("$($Entry.text)" -replace '\s+', ' ').Trim()
    $t = ($t -replace '^(After hours\.\s*)+', '').Trim()
    if ($t.Length -le $Max) { return $t }
    $cut = $t.Substring(0, $Max)
    foreach ($sep in @('. ', '; ', ', ', ' ')) {
        $i = $cut.LastIndexOf($sep)
        if ($i -ge [int]($Max * 0.4)) { return ($cut.Substring(0, $i).TrimEnd(' ', ',', ';', ':') + ' ...') }
    }
    return ($cut.TrimEnd() + ' ...')
}

# ---------------------------------------------------------------------------------------------
# Input
# ---------------------------------------------------------------------------------------------
$inv = [System.Globalization.CultureInfo]::InvariantCulture
$Source = 'CSV'
if ([string]::IsNullOrWhiteSpace($Path)) { $Source = 'Dispatch' }

if ($Source -eq 'Dispatch') {
    if (-not ($PSBoundParameters.ContainsKey('FromDate') -and $PSBoundParameters.ContainsKey('ToDate'))) {
        throw 'The Dispatch source needs -FromDate and -ToDate (so days already in Clockify are not reloaded). For the CSV backup, pass -Path.'
    }
    if ($ToDate.Date -lt $FromDate.Date) { throw '-ToDate is before -FromDate.' }
    if (-not (Test-Path -LiteralPath $DispatchPath -PathType Leaf)) {
        throw "Dispatch backup not found: $DispatchPath. Ask Claude to refresh the Dispatch backup, or use the CSV backup with -Path."
    }
    $resolvedPath = (Resolve-Path -LiteralPath $DispatchPath).ProviderPath
    if (-not $OutputFolder) {
        $OutputFolder = Join-Path $HOME ('OneDrive - ProteconTech\Documents\Timesheets\{0}\ClockifyImport' -f $FromDate.ToString('yyyy-MM', $inv))
    }
}
else {
    $resolvedPath = (Resolve-Path -LiteralPath $Path).ProviderPath
    if (-not $OutputFolder) { $OutputFolder = Join-Path (Split-Path -Path $resolvedPath -Parent) 'ClockifyImport' }
}
if (-not (Test-Path -LiteralPath $OutputFolder)) {
    New-Item -ItemType Directory -Path $OutputFolder -Force -WhatIf:$false | Out-Null
}
$OutputFolder = (Resolve-Path -LiteralPath $OutputFolder).ProviderPath
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$mode = 'Apply'
if ($WhatIfPreference) { $mode = 'WhatIf' }
if ($PreviewInput) { $mode = 'Preview' }
$resultsPath = Join-Path $OutputFolder ("ClockifyImport-{0}-{1}.csv" -f $mode, $stamp)
$transcriptPath = Join-Path $OutputFolder ("ClockifyImport-{0}-{1}.log" -f $mode, $stamp)
Start-Transcript -LiteralPath $transcriptPath -WhatIf:$false | Out-Null

try {
    Write-Host ("{0} v{1} | Mode: {2} | Source: {3} | PowerShell {4}" -f $ScriptName, $ScriptVersion, $mode, $Source, $PSVersionTable.PSVersion)
    Write-Host "  Input : $resolvedPath"

    $tz = Resolve-TimeZone -Id $TimeZoneId
    Write-Host "  Time zone of the input: $($tz.Id)"

    $rows = [System.Collections.Generic.List[object]]::new()      # blocks to load
    $notLoaded = [System.Collections.Generic.List[object]]::new() # Dispatch entries that cannot be loaded

    if ($Source -eq 'Dispatch') {
        $map = @{ 'ProteconTech Internal' = 'Internal Work' }
        if ($ProjectMapPath -and (Test-Path -LiteralPath $ProjectMapPath -PathType Leaf)) {
            $mapFile = Import-PowerShellDataFile -LiteralPath $ProjectMapPath
            if (-not $mapFile.ContainsKey('Projects') -or $mapFile['Projects'] -isnot [hashtable]) {
                throw "Project map file has no Projects table: $ProjectMapPath"
            }
            foreach ($k in $mapFile['Projects'].Keys) { $map[[string]$k] = [string]$mapFile['Projects'][$k] }
            Write-Host ("  Project map: {0} ({1} tags)" -f $ProjectMapPath, $mapFile['Projects'].Count)
        }
        else {
            Write-Warning "Project map file not found: $ProjectMapPath. Only 'ProteconTech Internal' is mapped; other tags are listed as NeedsProject."
        }
        if ($ProjectMap) { foreach ($k in $ProjectMap.Keys) { $map[[string]$k] = [string]$ProjectMap[$k] } }

        $backup = Get-Content -LiteralPath $resolvedPath -Raw -Encoding UTF8 | ConvertFrom-Json
        if (-not $backup.PSObject.Properties['days']) { throw "Not a Dispatch backup (no 'days'): $resolvedPath" }
        $generated = $null
        if ($backup.PSObject.Properties['generatedAt'] -and $backup.generatedAt) { $generated = ConvertTo-UtcDateTime $backup.generatedAt }
        $ver = ''
        if ($backup.PSObject.Properties['version']) { $ver = "$($backup.version)" }
        if ($generated) {
            $genLocal = [System.TimeZoneInfo]::ConvertTimeFromUtc($generated, $tz)
            Write-Host ("  Dispatch backup: version {0}, written {1} ET" -f $ver, $genLocal.ToString('yyyy-MM-dd HH:mm', $inv))
            if ($genLocal -lt $ToDate.Date.AddDays(1)) {
                Write-Warning ("The Dispatch backup was written {0}, before the end of {1}. Entries added after that are missing: ask Claude to refresh the Dispatch backup first, or use the CSV backup." -f $genLocal.ToString('yyyy-MM-dd HH:mm', $inv), $ToDate.ToString('yyyy-MM-dd', $inv))
            }
        }
        $pendingPath = Join-Path (Split-Path -Path $resolvedPath -Parent) 'dispatch-offline-pending.json'
        if (Test-Path -LiteralPath $pendingPath -PathType Leaf) {
            try {
                $pending = Get-Content -LiteralPath $pendingPath -Raw -Encoding UTF8 | ConvertFrom-Json
                $pc = @($pending.items).Count + @($pending.deletes).Count
                if ($pc -gt 0) { Write-Warning "$pc offline Dispatch change(s) are still pending (dispatch-offline-pending.json) and are not in this backup. Send them to Claude first." }
            }
            catch { Write-Warning "Could not read $pendingPath : $($_.Exception.Message)" }
        }
        $deleted = @()
        if ($backup.PSObject.Properties['deleted'] -and $backup.deleted) { $deleted = @($backup.deleted | ForEach-Object { "$_" }) }

        foreach ($dayProp in ($backup.days.PSObject.Properties | Sort-Object Name)) {
            $date = [datetime]::MinValue
            if (-not [datetime]::TryParseExact($dayProp.Name, 'yyyy-MM-dd', $inv, [System.Globalization.DateTimeStyles]::None, [ref]$date)) { continue }
            if ($date -lt $FromDate.Date -or $date -gt $ToDate.Date) { continue }

            $dayBlocks = [System.Collections.Generic.List[object]]::new()
            foreach ($e in @($dayProp.Value)) {
                $id = "$($e.id)"
                $why = $null
                $startT = ConvertFrom-DispatchTime $e.time
                $mins = ConvertFrom-DispatchDuration $e.duration
                $tag = "$($e.tag)".Trim()
                if ($deleted -contains $id) { $why = 'Excluded'; $note = 'Deleted in Dispatch' }
                elseif ($id -match '-day$') { $why = 'Excluded'; $note = 'Day-frame note, not a task' }
                elseif ($null -eq $startT) { $why = 'NeedsTime'; $note = "Time field: '$($e.time)'" }
                elseif ($null -eq $mins -or $mins -le 0) { $why = 'NeedsDuration'; $note = "Duration field: '$($e.duration)'" }
                elseif (-not $map.ContainsKey($tag)) { $why = 'NeedsProject'; $note = "Tag '$tag' is not in the project map" }
                $billText = "$($e.billable)".Trim().ToLowerInvariant()
                $billable = ($billText -eq 'billable')
                if (-not $why -and $billText -notin @('billable', 'non-billable')) { $why = 'NeedsProject'; $note = "Billable field: '$($e.billable)'" }
                $desc = Get-ShortDescription -Entry $e -Max $MaxDescriptionLength
                if ($why) {
                    $notLoaded.Add([pscustomobject]@{
                        Action = $why; Date = $dayProp.Name; Start = "$($e.time)"; End = ''; Hours = "$($e.duration)"
                        Project = $tag; Billable = "$($e.billable)"; Description = $desc; EntryId = $note
                        Source = 'Dispatch'; SourceId = $id; Row = $null
                    })
                    continue
                }
                $dayBlocks.Add([pscustomobject]@{ Id = $id; Start = $date.Add($startT); Minutes = $mins; Project = $map[$tag]; Billable = $billable; Description = $desc })
            }
            # Lay overlapping entries end to end in time order (parallel chats), keeping each duration.
            $cursor = [datetime]::MinValue
            foreach ($blk in ($dayBlocks | Sort-Object Start, Id)) {
                $startLocal = $blk.Start; $shift = ''
                if ($startLocal -lt $cursor) { $shift = "moved from $($startLocal.ToString('HH:mm', $inv))"; $startLocal = $cursor }
                $endLocal = $startLocal.AddMinutes($blk.Minutes)
                $cursor = $endLocal
                $rows.Add([pscustomobject]@{
                    Line        = $blk.Id
                    Date        = $date
                    StartLocal  = $startLocal
                    EndLocal    = $endLocal
                    StartUtc    = [System.TimeZoneInfo]::ConvertTimeToUtc([datetime]::SpecifyKind($startLocal, 'Unspecified'), $tz)
                    EndUtc      = [System.TimeZoneInfo]::ConvertTimeToUtc([datetime]::SpecifyKind($endLocal, 'Unspecified'), $tz)
                    Project     = $blk.Project
                    Billable    = $blk.Billable
                    Description = $blk.Description
                    Minutes     = [double]$blk.Minutes
                    Source      = 'Dispatch'
                    SourceId    = $blk.Id
                    Shift       = $shift
                })
            }
        }
        if ($notLoaded.Count -gt 0) {
            Write-Warning ("{0} Dispatch entr(ies) in range cannot be loaded (no time, no duration or unmapped tag); see the Needs*/Excluded rows in the CSV." -f $notLoaded.Count)
        }
        $shifted = @($rows | Where-Object { $_.Shift }).Count
        if ($shifted -gt 0) { Write-Host "  $shifted overlapping block(s) laid end to end after the block before them." }
    }
    else {
        $raw = @(Import-Csv -LiteralPath $resolvedPath)
        if ($raw.Count -eq 0) { throw 'The input CSV has no rows.' }
        foreach ($col in 'Date', 'Start', 'End', 'Project', 'Billable', 'Description') {
            if (-not ($raw[0].PSObject.Properties.Name -contains $col)) { throw "Input CSV is missing the '$col' column." }
        }

        $lineNo = 1
        foreach ($r in $raw) {
            $lineNo++
            if ([string]::IsNullOrWhiteSpace($r.Date)) { continue }
            if ($r.PSObject.Properties.Name -contains 'Minutes' -and "$($r.Minutes)".Trim() -eq '0') { continue }

            $date = [datetime]::ParseExact($r.Date.Trim(), 'yyyy-MM-dd', $inv)
            if ($PSBoundParameters.ContainsKey('FromDate') -and $date -lt $FromDate.Date) { continue }
            if ($PSBoundParameters.ContainsKey('ToDate') -and $date -gt $ToDate.Date) { continue }

            $startT = [datetime]::ParseExact($r.Start.Trim(), 'HH:mm', $inv).TimeOfDay
            $endT   = [datetime]::ParseExact($r.End.Trim(), 'HH:mm', $inv).TimeOfDay
            $startLocal = $date.Add($startT)
            $endLocal = $date.Add($endT)
            if ($endLocal -le $startLocal) { $endLocal = $endLocal.AddDays(1) }   # block runs past midnight

            $billableText = "$($r.Billable)".Trim().ToLowerInvariant()
            if ($billableText -notin @('true', 'false')) {
                throw "Line ${lineNo}: Billable must be true or false (got '$($r.Billable)'). Fix the project mapping first."
            }
            $desc = "$($r.Description)".Trim()
            if ([string]::IsNullOrWhiteSpace($desc)) { throw "Line ${lineNo}: Description is empty." }

            $rows.Add([pscustomobject]@{
                Line        = $lineNo
                Date        = $date
                StartLocal  = $startLocal
                EndLocal    = $endLocal
                StartUtc    = [System.TimeZoneInfo]::ConvertTimeToUtc([datetime]::SpecifyKind($startLocal, 'Unspecified'), $tz)
                EndUtc      = [System.TimeZoneInfo]::ConvertTimeToUtc([datetime]::SpecifyKind($endLocal, 'Unspecified'), $tz)
                Project     = "$($r.Project)".Trim()
                Billable    = ($billableText -eq 'true')
                Description = $desc
                Minutes     = ($endLocal - $startLocal).TotalMinutes
                Source      = 'CSV'
                SourceId    = "line $lineNo"
                Shift       = ''
            })
        }
    }

    $csvParams = @{ LiteralPath = $resultsPath; Encoding = 'UTF8'; WhatIf = $false }
    if ($PSVersionTable.PSVersion.Major -lt 6) { $csvParams.NoTypeInformation = $true }

    if ($rows.Count -gt 0) {
        $dates = @($rows | Select-Object -ExpandProperty Date -Unique | Sort-Object)
        Write-Host ("  Blocks: {0} on {1} day(s), {2} to {3}, {4} in total" -f $rows.Count, $dates.Count,
            $dates[0].ToString('yyyy-MM-dd'), $dates[-1].ToString('yyyy-MM-dd'),
            (Format-Hm (($rows | Measure-Object -Property Minutes -Sum).Sum)))
    }

    if ($PreviewInput) {
        Write-Host ''
        Write-Host '== Blocks (input only; Clockify not contacted) =='
        $preview = foreach ($r in ($rows | Sort-Object StartLocal)) {
            [pscustomobject]@{
                Action = 'Block'; Date = $r.Date.ToString('yyyy-MM-dd'); Start = $r.StartLocal.ToString('HH:mm'); End = $r.EndLocal.ToString('HH:mm')
                Hours = Format-Hm $r.Minutes; Project = $r.Project; Billable = $r.Billable; Description = $r.Description
                EntryId = $r.Shift; Source = $r.Source; SourceId = $r.SourceId
            }
        }
        $preview = @($preview) + @($notLoaded | Select-Object Action, Date, Start, End, Hours, Project, Billable, Description, EntryId, Source, SourceId)
        $preview | Format-Table Date, Start, End, Hours, Project, SourceId, Action -AutoSize | Out-String -Width 200 | Write-Host
        $rows | Group-Object Project | ForEach-Object {
            Write-Host ("    {0,-40} {1}" -f $_.Name, (Format-Hm (($_.Group | Measure-Object -Property Minutes -Sum).Sum)))
        }
        $preview | Select-Object Action, Date, Start, End, Hours, Project, Billable, Description, EntryId, Source, SourceId | Export-Csv @csvParams
        Write-Host "  Preview CSV : $resultsPath"
        Write-Host "  Transcript  : $transcriptPath"
        return
    }
    if ($rows.Count -eq 0) { throw 'No blocks to load after filtering.' }

    # -----------------------------------------------------------------------------------------
    # Sign in and look up workspace, projects and existing entries (read-only)
    # -----------------------------------------------------------------------------------------
    $script:ApiKey = Get-PlainApiKey
    $me = Invoke-Clockify -Method GET -Uri "$BaseUrl/user"
    Write-Host ("  Signed in as: {0} <{1}>" -f $me.name, $me.email)
    if (-not $WorkspaceId) { $WorkspaceId = $me.activeWorkspace }
    $workspaces = @(Invoke-Clockify -Method GET -Uri "$BaseUrl/workspaces")
    $ws = $workspaces | Where-Object { $_.id -eq $WorkspaceId } | Select-Object -First 1
    if (-not $ws) { throw "Workspace '$WorkspaceId' is not one of yours. Available: $(($workspaces | ForEach-Object { "$($_.name) ($($_.id))" }) -join '; ')" }
    Write-Host ("  Workspace   : {0} ({1})" -f $ws.name, $ws.id)

    $projects = Get-ClockifyPaged -Uri "$BaseUrl/workspaces/$WorkspaceId/projects?archived=false"
    $projectIdByName = @{}
    foreach ($p in $projects) { $projectIdByName[$p.name.Trim().ToLowerInvariant()] = $p.id }
    $missing = @($rows | Select-Object -ExpandProperty Project -Unique | Where-Object { -not $projectIdByName.ContainsKey($_.ToLowerInvariant()) })
    if ($missing.Count -gt 0) {
        throw ("Project(s) not found in Clockify: {0}. Projects available: {1}" -f ($missing -join '; '), (($projects | ForEach-Object { $_.name }) -join '; '))
    }
    foreach ($row in $rows) { $row | Add-Member -NotePropertyName ProjectId -NotePropertyValue $projectIdByName[$row.Project.ToLowerInvariant()] }

    $windowStart = Format-UtcIso ([System.TimeZoneInfo]::ConvertTimeToUtc([datetime]::SpecifyKind($dates[0], 'Unspecified'), $tz))
    $windowEnd   = Format-UtcIso ([System.TimeZoneInfo]::ConvertTimeToUtc([datetime]::SpecifyKind($dates[-1].AddDays(2), 'Unspecified'), $tz))
    $existingRaw = Get-ClockifyPaged -Uri ("$BaseUrl/workspaces/$WorkspaceId/user/$($me.id)/time-entries?start={0}&end={1}" -f $windowStart, $windowEnd)
    $existing = foreach ($e in $existingRaw) {
        if ($null -eq $e.timeInterval.end) { continue }   # running timer: leave it alone
        $sUtc = ConvertTo-UtcDateTime $e.timeInterval.start
        $eUtc = ConvertTo-UtcDateTime $e.timeInterval.end
        $localDate = [System.TimeZoneInfo]::ConvertTimeFromUtc($sUtc, $tz).Date
        if ($dates -notcontains $localDate) { continue }
        $d = ''
        if ($null -ne $e.description) { $d = "$($e.description)".Trim() }
        [pscustomobject]@{
            Id = $e.id; Description = $d; ProjectId = $e.projectId
            StartUtc = $sUtc; EndUtc = $eUtc; LocalDate = $localDate
            IsPlaceholder = ($d -eq $PlaceholderDescription.Trim())
        }
    }
    $existing = @($existing)
    $placeholders = @($existing | Where-Object IsPlaceholder)
    Write-Host ("  Existing entries on these dates: {0} ({1} placeholder)" -f $existing.Count, $placeholders.Count)

    # -----------------------------------------------------------------------------------------
    # Plan
    # -----------------------------------------------------------------------------------------
    $plan = [System.Collections.Generic.List[object]]::new()
    foreach ($row in ($rows | Sort-Object StartUtc)) {
        $same = $existing | Where-Object {
            -not $_.IsPlaceholder -and $_.ProjectId -eq $row.ProjectId -and $_.Description -eq $row.Description -and
            [math]::Abs(($_.StartUtc - $row.StartUtc).TotalMinutes) -lt 1 -and [math]::Abs(($_.EndUtc - $row.EndUtc).TotalMinutes) -lt 1
        } | Select-Object -First 1
        $overlap = $existing | Where-Object {
            -not $_.IsPlaceholder -and $_.StartUtc -lt $row.EndUtc -and $_.EndUtc -gt $row.StartUtc
        } | Select-Object -First 1
        $action = 'Create'; $note = $row.Shift
        if ($same) { $action = 'AlreadyInClockify'; $note = "Entry $($same.Id)" }
        elseif ($overlap -and -not $AllowOverlap) { $action = 'Conflict'; $note = "Overlaps existing entry '$($overlap.Description)' ($($overlap.Id))" }
        $plan.Add([pscustomobject]@{
            Action = $action; Date = $row.Date.ToString('yyyy-MM-dd'); Start = $row.StartLocal.ToString('HH:mm'); End = $row.EndLocal.ToString('HH:mm')
            Hours = Format-Hm $row.Minutes; Project = $row.Project; Billable = $row.Billable; Description = $row.Description
            EntryId = $note; Source = $row.Source; SourceId = $row.SourceId; Row = $row
        })
    }
    foreach ($nl in $notLoaded) { $plan.Add($nl) }
    foreach ($ph in $placeholders) {
        $action = 'PlaceholderKept'
        if ($RemovePlaceholders) { $action = 'DeletePlaceholder' }
        $plan.Add([pscustomobject]@{
            Action = $action; Date = $ph.LocalDate.ToString('yyyy-MM-dd')
            Start = [System.TimeZoneInfo]::ConvertTimeFromUtc($ph.StartUtc, $tz).ToString('HH:mm')
            End = [System.TimeZoneInfo]::ConvertTimeFromUtc($ph.EndUtc, $tz).ToString('HH:mm')
            Hours = Format-Hm ($ph.EndUtc - $ph.StartUtc).TotalMinutes; Project = ''; Billable = ''; Description = $ph.Description
            EntryId = $ph.Id; Source = 'Clockify'; SourceId = ''; Row = $null
        })
    }

    $toCreate = @($plan | Where-Object Action -eq 'Create')
    $toDelete = @($plan | Where-Object Action -eq 'DeletePlaceholder')
    Write-Host ''
    Write-Host '== Plan =='
    $plan | Group-Object Action | Sort-Object Name | ForEach-Object { Write-Host ("  {0,-18} {1}" -f $_.Name, $_.Count) }
    Write-Host '  New hours by project:'
    $toCreate | Group-Object Project | ForEach-Object {
        Write-Host ("    {0,-40} {1}" -f $_.Name, (Format-Hm (($_.Group | ForEach-Object { $_.Row.Minutes } | Measure-Object -Sum).Sum)))
    }
    if (@($plan | Where-Object Action -eq 'PlaceholderKept').Count -gt 0) {
        Write-Warning 'Placeholder entries are kept (no -RemovePlaceholders): those days will count twice in Clockify.'
    }
    if (@($plan | Where-Object Action -eq 'Conflict').Count -gt 0) {
        Write-Warning 'Some blocks overlap existing entries and will be skipped. See the Conflict rows in the CSV.'
    }

    # -----------------------------------------------------------------------------------------
    # Apply
    # -----------------------------------------------------------------------------------------
    $summary = "Create $($toCreate.Count) entries and delete $($toDelete.Count) placeholder entries in workspace '$($ws.name)'"
    $go = $false
    if ($toCreate.Count + $toDelete.Count -eq 0) {
        Write-Host '  Nothing to change.'
    }
    elseif ($WhatIfPreference) {
        $PSCmdlet.ShouldProcess($ws.name, $summary) | Out-Null
    }
    elseif ($Force -or $PSCmdlet.ShouldProcess($ws.name, $summary)) {
        $go = $true
    }

    if ($go) {
        Write-Host ''
        Write-Host '== Applying =='
        foreach ($day in ($plan | Group-Object Date | Sort-Object Name)) {
            foreach ($item in ($day.Group | Where-Object Action -eq 'DeletePlaceholder')) {
                try {
                    Invoke-Clockify -Method DELETE -Uri "$BaseUrl/workspaces/$WorkspaceId/time-entries/$($item.EntryId)" | Out-Null
                    $item.Action = 'PlaceholderDeleted'
                }
                catch { $item.Action = 'DeleteFailed'; $item.EntryId = "$($item.EntryId) | $($_.Exception.Message)" }
            }
            foreach ($item in ($day.Group | Where-Object Action -eq 'Create')) {
                $body = [ordered]@{
                    start       = Format-UtcIso $item.Row.StartUtc
                    end         = Format-UtcIso $item.Row.EndUtc
                    billable    = $item.Row.Billable
                    description = $item.Row.Description
                    projectId   = $item.Row.ProjectId
                }
                try {
                    $created = Invoke-Clockify -Method POST -Uri "$BaseUrl/workspaces/$WorkspaceId/time-entries" -Body $body
                    $item.Action = 'Created'; $item.EntryId = $created.id
                }
                catch { $item.Action = 'CreateFailed'; $item.EntryId = $_.Exception.Message }
            }
            $ok = @($day.Group | Where-Object Action -eq 'Created').Count
            $bad = @($day.Group | Where-Object { $_.Action -like '*Failed' }).Count
            Write-Host ("  {0}: {1} created, {2} failed" -f $day.Name, $ok, $bad)
        }
    }
    elseif ($toCreate.Count + $toDelete.Count -eq 0) {
        Write-Verbose 'Nothing to apply.'
    }
    elseif ($WhatIfPreference) {
        Write-Host '  WhatIf: no changes made.'
    }
    else {
        Write-Host '  Not confirmed: no changes made.'
    }

    $plan | Select-Object Action, Date, Start, End, Hours, Project, Billable, Description, EntryId, Source, SourceId |
        Export-Csv @csvParams

    Write-Host ''
    Write-Host '== Summary =='
    $plan | Group-Object Action | Sort-Object Name | ForEach-Object { Write-Host ("  {0,-18} {1}" -f $_.Name, $_.Count) }
    Write-Host "  Results CSV : $resultsPath"
    Write-Host "  Transcript  : $transcriptPath"
    if (@($plan | Where-Object { $_.Action -like '*Failed' }).Count -gt 0) { $script:ExitCode = 1 }
}
finally {
    $script:ApiKey = $null
    try { Stop-Transcript -WhatIf:$false | Out-Null } catch { Write-Verbose "Transcript was not running." }
}
exit $script:ExitCode

# End of Script
