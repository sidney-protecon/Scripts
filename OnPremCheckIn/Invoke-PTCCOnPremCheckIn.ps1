#Requires -Version 5.1
#Requires -PSEdition Desktop
#Requires -RunAsAdministrator
<#
.SYNOPSIS
    Checks in checked-out and never-checked-in files on the on-prem SharePoint
    farm so that the migration can copy them.

.DESCRIPTION
    Runs on a SharePoint Server farm server, in Windows PowerShell 5.1 with the
    Microsoft.SharePoint.PowerShell snap-in (SharePoint Management Shell).

    For every URL in the input CSV (a site collection or a subsite), the script
    walks that web and, unless -NoSubwebs is used, all of its subwebs. In every
    document library it finds two kinds of files:

      CheckedOut      Files that have a checked-in version but are currently
                      checked out to someone. The migration only copies their
                      last checked-in version.
      NeverCheckedIn  Files that were uploaded but never checked in. Only the
                      person who uploaded them can see them, so the migration
                      cannot copy them at all. They are taken over by the
                      account running this script, then checked in.

    Default mode is PREVIEW: nothing is changed. The script lists every file it
    would check in. Use -Apply with -ApprovalReference to make the changes.

    Check-in type (Auto, the default): a minor (draft) check-in when the library
    has minor versions enabled, otherwise a major check-in. Use -CheckInType to
    force Major or Minor.

    Each changed file is read back after check-in and is only reported as
    CheckedIn when it is no longer checked out.

    The run is restart-safe. Results are appended to the results CSV after each
    input URL, and the checkpoint is replaced atomically with a .bak copy kept.
    Use -ResumeRunFolder to continue a stopped run; completed inputs are skipped.
    A preview run folder cannot be resumed with -Apply (and the reverse); start
    a new run instead.

    A subweb or library that cannot be read is recorded as WebError or
    ListError and the walk continues. An input with a WebError, ListError,
    Failed or TakenOverNotCheckedIn row stays failed, so -ResumeRunFolder
    retries it. Rescanning is safe: files already checked in are not found
    again.

    The results file names the users who held each file. Treat it as an
    internal working file.

.PARAMETER InputCsvPath
    CSV with a Url column (on-prem web URL). Optional column: NodeId.
    Comma- or semicolon-delimited. If omitted, the script asks for it.

.PARAMETER Apply
    Make the changes. Without it the script only previews.

.PARAMETER ApprovalReference
    Required with -Apply. Who approved the check-in and when (at least 10
    characters). Written into every check-in comment and the results file.

.PARAMETER Category
    Which files to handle: Both (default), CheckedOut or NeverCheckedIn.

.PARAMETER CheckInType
    Auto (default), Major or Minor. Minor is only used in libraries that have
    minor versions enabled; other libraries get a major check-in, shown as
    Major in the CheckInType column.

.PARAMETER NoSubwebs
    Only process the listed webs, not their subwebs.

.PARAMETER IncludeSystemLibraries
    Also process hidden libraries and libraries under _catalogs (master pages,
    page layouts, solutions). Excluded by default.

.PARAMETER OutputRoot
    Folder for run folders. Default: $HOME\Documents\Migration\Reports\OnPremCheckIn
    Relative paths are resolved from the current PowerShell location.

.PARAMETER ResumeRunFolder
    An existing run folder to continue. Inputs already completed are skipped.
    The run folder must come from a run of the same mode (preview or apply).

.PARAMETER Version
    Print the script version and exit.

.EXAMPLE
    & "$HOME\Documents\Migration\Invoke-PTCCOnPremCheckIn.ps1" -InputCsvPath "$HOME\Documents\Migration\CheckIn_Input.csv"

    Preview: lists every file that would be checked in. Changes nothing.

.EXAMPLE
    & "$HOME\Documents\Migration\Invoke-PTCCOnPremCheckIn.ps1" -InputCsvPath "$HOME\Documents\Migration\CheckIn_Input.csv" -Apply -ApprovalReference "Client go-ahead, status meeting 6 Nov 2026 (Jane Doe)"

    Checks the files in, after one confirmation prompt.

.EXAMPLE
    & "$HOME\Documents\Migration\Invoke-PTCCOnPremCheckIn.ps1" -InputCsvPath "$HOME\Documents\Migration\CheckIn_Input.csv" -Apply -ApprovalReference "Client go-ahead, status meeting 6 Nov 2026 (Jane Doe)" -WhatIf

    Same as preview; -WhatIf never changes anything.

.EXAMPLE
    & "$HOME\Documents\Migration\Invoke-PTCCOnPremCheckIn.ps1" -InputCsvPath "$HOME\Documents\Migration\CheckIn_Input.csv" -Apply -ApprovalReference "Client go-ahead, status meeting 6 Nov 2026 (Jane Doe)" -ResumeRunFolder "$HOME\Documents\Migration\Reports\OnPremCheckIn\20261107-090000_SERVER"

    Continues a stopped apply run.

.NOTES
    Script    : Invoke-PTCCOnPremCheckIn.ps1
    Version   : 2.0.0
    Author    : Sidney Robin, ProteconCorp, LLC; assisted by ProteconCorp, LLC's commercially containerized AI
    Contact   : sidney.robin@protecontech.com
    Copyright : (c) 2026 ProteconCorp, LLC. All rights reserved.
    License   : Proprietary to ProteconCorp, LLC. Not for distribution without written
                authorization from ProteconCorp, LLC. A copy given to a client under a
                specific sharing agreement does not grant rights to later versions.
    Requires: Windows PowerShell 5.1 (Desktop), SharePoint Server farm server,
              Microsoft.SharePoint.PowerShell snap-in, run as administrator,
              by a member of the SharePoint Farm Administrators group with
              SharePoint shell access (Add-SPShellAdmin) to the configuration
              database and every content database involved. If the preview
              reports access denied on a site, the account also needs Full
              Control on that web application (user policy) or site
              collection administrator rights.

    Run the script with & (as in the examples), not dot-sourced: it sets an
    exit code (0 = no problems, 1 = at least one failed file or error).

    Before running -Apply:
      - Run it BEFORE sites are locked or content databases are set
        read-only for the migration. Read-only sites are skipped.
      - Never-checked-in files often have required columns with no value.
        Their check-in fails after take-over (TakenOverNotCheckedIn): the file
        is then checked out to the account running the script. Fill in the
        required columns and rerun with -ResumeRunFolder (the input stays
        failed, so it is retried); the file is found again as CheckedOut.
      - Checking in a file checked out to someone else publishes what is
        on the server: edits the holder saved to the server while it was
        checked out become visible to everyone with access. Edits on the
        holder's own computer (offline checkout) are not included.
      - Auto check-in type creates a draft (0.x) in libraries with minor
        versions, and a major check-in goes to Pending in libraries with
        content approval. Confirm the migration tool's draft and version
        settings, or force -CheckInType Major.

    Exit codes: 0 = success, or the confirmation was declined (nothing
    changed); 1 = at least one Failed, TakenOverNotCheckedIn, InputError,
    WebError or ListError.

    Changelog
    2.0.0 (2026-12-04)
      - Renamed (ProteconCorp, LLC naming); examples made client-neutral. The script holds
        no client values, so it needs no client profile. Behaviour unchanged from 1.1.2.
    1.1.2 (2026-11-09)
      - Fix: an input with Failed or TakenOverNotCheckedIn files now stays
        failed, so -ResumeRunFolder retries it. Before, it was marked
        completed and the documented rerun skipped it (N-1).
      - Fix: declining the confirmation now exits with code 0 instead of
        leaving $LASTEXITCODE from an earlier command (N-2).
      - Fix: a web's own libraries are processed before its subwebs are
        listed, so a failure listing subwebs no longer skips them (N-3).
      - Fix: SharePoint objects opened by Get-SPWeb (including the site
        collection behind each one) are disposed per input through an
        assignment collection (N-4).
      - Fix: -CheckInType Minor falls back to a major check-in in libraries
        without minor versions instead of failing every file (N-5).
      - Help: checking in someone else's checkout publishes the edits they
        saved to the server (N-6).
      - Fix: a new run started in the same second as another no longer
        reuses that run's folder and checkpoint (it skipped every input).
      - Fix: subwebs, libraries, files and never-checked-in files are read
        through get_ methods, so a read failure is reported with its real
        cause. PowerShell turns an exception in a property getter into
        $null; a file that failed to load was skipped without a row.
      - -Version sets exit code 0.
    1.1.1 (2026-11-09)
      - Fix: Stop-Transcript no longer passes -WhatIf/-Confirm (not supported
        in Windows PowerShell 5.1; every run ended with an error). The
        transcript is now stopped in a finally block.
      - Fix: web URLs with spaces or encoded characters are compared decoded.
      - Fix: relative -OutputRoot, -ResumeRunFolder and -InputCsvPath are
        resolved to full paths; surrounding quotes are stripped.
      - Fix: the checkpoint records the run mode; a preview run folder can no
        longer be resumed with -Apply (it skipped every input).
      - Fix: preflight separates missing shell access from not being a farm
        administrator; input errors include a shell-access hint.
      - Fix: a subweb or library that cannot be read is recorded (WebError,
        ListError) and the walk continues; the input stays failed for resume.
      - Fix: semicolon-delimited input CSVs are detected.
      - Fix: check-in comment length is validated (SharePoint limit 1023).
      - New action TakenOverNotCheckedIn when check-in fails after take-over.
      - Read-only site collections are skipped in apply and flagged in preview.
      - Preview no longer counts a file twice when it is held by the account
        running the script.
      - Exit code 1 when anything failed; 50 x 500 ms retry on checkpoint and
        results writes; -InputCsvPath is asked for when omitted.
    1.1.0 (2026-11-06)
      - Preflight stops unless the account is a SharePoint farm administrator
        (SPFarm.CurrentUserIsAdministrator).
      - Banner shows the farm administrator check.
    1.0.0 (2026-11-06)
      - First release. Preview by default; -Apply with -ApprovalReference.
      - CheckedOut: checks in files checked out to anyone.
      - NeverCheckedIn: SPDocumentLibrary.CheckedOutFiles, TakeOverCheckOut,
        then check-in of the item by its list item ID.
      - Auto check-in type (minor when the library has minor versions).
      - Read-back verification after each check-in.
      - Subweb walk with de-duplication of webs reached from more than one
        input.
      - Per-input results append, atomic checkpoint with .bak, -ResumeRunFolder.
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High', DefaultParameterSetName = 'Run')]
param(
    [Parameter(ParameterSetName = 'Run')]
    [string]$InputCsvPath,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$Apply,

    [Parameter(ParameterSetName = 'Run')]
    [string]$ApprovalReference,

    [Parameter(ParameterSetName = 'Run')]
    [ValidateSet('Both', 'CheckedOut', 'NeverCheckedIn')]
    [string]$Category = 'Both',

    [Parameter(ParameterSetName = 'Run')]
    [ValidateSet('Auto', 'Major', 'Minor')]
    [string]$CheckInType = 'Auto',

    [Parameter(ParameterSetName = 'Run')]
    [switch]$NoSubwebs,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$IncludeSystemLibraries,

    [Parameter(ParameterSetName = 'Run')]
    [string]$OutputRoot = (Join-Path -Path $HOME -ChildPath 'Documents\Migration\Reports\OnPremCheckIn'),

    [Parameter(ParameterSetName = 'Run')]
    [string]$ResumeRunFolder,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$ScriptVersion = '2.0.0'
$CHECKIN_COMMENT_BASE = 'Checked in for the SharePoint Online migration'
$MAX_COMMENT_LENGTH = 1023
$PAGE_SIZE = 2000
$WRITE_RETRY_COUNT = 50
$WRITE_RETRY_DELAY_MS = 500
$FILE_PROBLEM_ACTIONS = @('Failed', 'TakenOverNotCheckedIn')

if ($Version) {
    Write-Output -InputObject "Invoke-PTCCOnPremCheckIn $ScriptVersion"
    exit 0
}

#region Helpers
function Invoke-PTCCWithWriteRetry {
    # Runs a file write, retrying for short locks (antivirus, backup agents).
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][scriptblock]$Action,
        [Parameter(Mandatory)][string]$Description
    )
    for ($attempt = 1; $attempt -le $WRITE_RETRY_COUNT; $attempt++) {
        try {
            & $Action
            return
        }
        catch {
            if ($attempt -eq $WRITE_RETRY_COUNT) {
                throw ('Could not write ' + $Description + ' after ' + $WRITE_RETRY_COUNT + ' attempts: ' + $_.Exception.Message)
            }
            Start-Sleep -Milliseconds $WRITE_RETRY_DELAY_MS
        }
    }
}

function Resolve-PTCCFullPath {
    # Strips quotes and turns a relative path into a full path from the current PowerShell location.
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory)][string]$Path)
    $clean = $Path.Trim().Trim('"').Trim("'")
    return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($clean)
}

function Write-PTCCCheckpoint {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][object]$State
    )
    $tmp = $Path + '.tmp'
    $bak = $Path + '.bak'
    $json = $State | ConvertTo-Json -Depth 6
    $encoding = New-Object -TypeName System.Text.UTF8Encoding -ArgumentList $false
    Invoke-PTCCWithWriteRetry -Description 'the checkpoint' -Action {
        [System.IO.File]::WriteAllText($tmp, $json, $encoding)
        if ([System.IO.File]::Exists($Path)) {
            [System.IO.File]::Replace($tmp, $Path, $bak)
        }
        else {
            [System.IO.File]::Move($tmp, $Path)
        }
    }
}

function Get-PTCCCheckInMode {
    [CmdletBinding()]
    [OutputType('Microsoft.SharePoint.SPCheckinType')]
    param(
        [Parameter(Mandatory)][object]$List,
        [Parameter(Mandatory)][string]$Requested
    )
    switch ($Requested) {
        'Major' { return [Microsoft.SharePoint.SPCheckinType]::MajorCheckIn }
        'Minor' {
            if ($List.EnableMinorVersions) { return [Microsoft.SharePoint.SPCheckinType]::MinorCheckIn }
            return [Microsoft.SharePoint.SPCheckinType]::MajorCheckIn
        }
        default {
            if ($List.EnableMinorVersions) { return [Microsoft.SharePoint.SPCheckinType]::MinorCheckIn }
            return [Microsoft.SharePoint.SPCheckinType]::MajorCheckIn
        }
    }
}

function ConvertTo-PTCCResultRow {
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [string]$NodeId, [string]$InputUrl, [string]$WebUrl, [string]$Library,
        [string]$FileUrl, [string]$FileCategory, [string]$HeldBy, [string]$CheckOutType,
        [string]$Action, [string]$CheckInMode, [string]$Message
    )
    [pscustomobject]@{
        NodeId            = $NodeId
        InputUrl          = $InputUrl
        WebUrl            = $WebUrl
        Library           = $Library
        FileUrl           = $FileUrl
        Category          = $FileCategory
        HeldBy            = $HeldBy
        CheckOutType      = $CheckOutType
        Action            = $Action
        CheckInType       = $CheckInMode
        ApprovalReference = $script:ApprovalRefForRows
        Message           = $Message
        Timestamp         = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss')
        ScriptVersion     = $ScriptVersion
    }
}

function Test-PTCCSkipList {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory)][object]$List,
        [switch]$IncludeSystem
    )
    if ($List.BaseType -ne [Microsoft.SharePoint.SPBaseType]::DocumentLibrary) { return $true }
    if ($IncludeSystem) { return $false }
    if ($List.Hidden) { return $true }
    if ($List.RootFolder.Url -like '_catalogs*') { return $true }
    return $false
}

function Invoke-PTCCFileCheckIn {
    # Checks in one file and reads it back. Returns @(Action, Message, ServerRelativeUrl).
    # Called only after the orchestrator-level confirmation; -Preview reports without changing anything.
    [CmdletBinding()]
    [OutputType([object[]])]
    param(
        [Parameter(Mandatory)][object]$Web,
        [Parameter(Mandatory)][object]$List,
        [Parameter(Mandatory)][int]$ItemId,
        [Parameter(Mandatory)][string]$DisplayUrl,
        [Parameter(Mandatory)][Microsoft.SharePoint.SPCheckinType]$Mode,
        [Parameter(Mandatory)][string]$Comment,
        [Parameter(Mandatory)][string]$RunAccount,
        [switch]$TakeOverFirst,
        [object]$CheckedOutFile,
        [string]$PreviewNote = '',
        [switch]$Preview
    )
    if ($Preview) { return @('WouldCheckIn', $PreviewNote, $DisplayUrl) }
    $fileUrl = $DisplayUrl
    $tookOver = $false
    try {
        if ($TakeOverFirst) {
            # [ACTION]: Taking over a file that was uploaded but never checked in
            # Reason: Only the uploader can see it; the migration cannot copy it until it is checked in
            # Verification: The file appears under the run account in Library Settings > Manage files which have no checked in version
            $CheckedOutFile.TakeOverCheckOut()
            $tookOver = $true
        }
        $file = $List.GetItemById($ItemId).File
        if ($null -eq $file -or -not $file.Exists) {
            throw 'File not found.'
        }
        $fileUrl = $file.ServerRelativeUrl
        if ($file.CheckOutType -ne [Microsoft.SharePoint.SPFile+SPCheckOutType]::None) {
            # [ACTION]: Checking in the file with the approval reference in the comment
            # Reason: The migration only copies checked-in content
            # Verification: Read back below; the file must no longer be checked out
            $file.CheckIn($Comment, $Mode)
        }
        $verify = $Web.GetFile($fileUrl)
        if ($verify.CheckOutType -eq [Microsoft.SharePoint.SPFile+SPCheckOutType]::None) {
            $action = 'CheckedIn'
            if ($TakeOverFirst) { $action = 'TookOverAndCheckedIn' }
            return @($action, ('Now version ' + $verify.UIVersionLabel), $fileUrl)
        }
        throw 'Still checked out after check-in.'
    }
    catch {
        $reason = $_.Exception.Message
        if ($tookOver) {
            $msg = 'Check-in failed after take-over: ' + $reason + ' The file is now checked out to ' + $RunAccount + '. Fix the cause (often required columns with no value), then rerun with -ResumeRunFolder.'
            return @('TakenOverNotCheckedIn', $msg, $fileUrl)
        }
        return @('Failed', $reason, $fileUrl)
    }
}
#endregion Helpers

#region Preflight
if (-not (Get-PSSnapin -Name 'Microsoft.SharePoint.PowerShell' -ErrorAction SilentlyContinue)) {
    Add-PSSnapin -Name 'Microsoft.SharePoint.PowerShell'
}
$farm = $null
try {
    $farm = Get-SPFarm -ErrorAction Stop
}
catch {
    throw ('Could not read the SharePoint farm: ' + $_.Exception.Message + ' This account may be missing SharePoint shell access. A farm administrator can grant it with Add-SPShellAdmin (configuration database and each content database). Then run the script again.')
}
$isFarmAdmin = $false
try { $isFarmAdmin = [bool]$farm.CurrentUserIsAdministrator() } catch { $isFarmAdmin = $false }
if (-not $isFarmAdmin) {
    throw 'This account is not a SharePoint farm administrator. Ask for membership of the Farm Administrators group (Central Administration, Security, Manage the farm administrators group), sign out and back in, then run the script again.'
}
$runAccount = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name

if ([string]::IsNullOrWhiteSpace($InputCsvPath)) {
    $InputCsvPath = Read-Host -Prompt 'Path to the input CSV (needs a Url column)'
}
if ([string]::IsNullOrWhiteSpace($InputCsvPath)) { throw 'No input CSV path was given.' }
$InputCsvPath = Resolve-PTCCFullPath -Path $InputCsvPath
if (-not (Test-Path -LiteralPath $InputCsvPath -PathType Leaf)) {
    throw "Input CSV not found: $InputCsvPath"
}
$inputs = @(Import-Csv -LiteralPath $InputCsvPath)
if ($inputs.Count -eq 0) { throw 'The input CSV has no rows.' }
$headers = @($inputs[0].PSObject.Properties.Name)
if (-not ($headers -contains 'Url') -and $headers.Count -eq 1 -and $headers[0] -like '*;*') {
    $inputs = @(Import-Csv -LiteralPath $InputCsvPath -Delimiter ';')
    if ($inputs.Count -eq 0) { throw 'The input CSV has no rows.' }
    $headers = @($inputs[0].PSObject.Properties.Name)
}
if (-not ($headers -contains 'Url')) { throw 'The input CSV needs a Url column.' }
$hasNodeId = $headers -contains 'NodeId'
$inputs = @($inputs | Where-Object { -not [string]::IsNullOrWhiteSpace($_.Url) })
if ($inputs.Count -eq 0) { throw 'The input CSV has no rows with a Url value.' }

$isLive = $false
if ($Apply -and -not $WhatIfPreference) { $isLive = $true }
$runMode = 'Preview'
if ($isLive) { $runMode = 'Apply' }

$script:ApprovalRefForRows = ''
$comment = $CHECKIN_COMMENT_BASE
if ($Apply) {
    if ([string]::IsNullOrWhiteSpace($ApprovalReference) -or $ApprovalReference.Trim().Length -lt 10) {
        throw '-Apply needs -ApprovalReference of at least 10 characters (who approved, and when).'
    }
    $script:ApprovalRefForRows = $ApprovalReference.Trim()
    $comment = $CHECKIN_COMMENT_BASE + ' (' + $script:ApprovalRefForRows + ')'
    if ($comment.Length -gt $MAX_COMMENT_LENGTH) {
        $maxRef = $MAX_COMMENT_LENGTH - $CHECKIN_COMMENT_BASE.Length - 3
        throw ('-ApprovalReference is too long. SharePoint check-in comments hold ' + $MAX_COMMENT_LENGTH + ' characters; keep -ApprovalReference to ' + $maxRef + ' characters or fewer.')
    }
}

if (-not [string]::IsNullOrWhiteSpace($ResumeRunFolder)) {
    $resumePath = Resolve-PTCCFullPath -Path $ResumeRunFolder
    if (-not (Test-Path -LiteralPath $resumePath -PathType Container)) { throw "Resume folder not found: $resumePath" }
    $runFolder = (Resolve-Path -LiteralPath $resumePath).ProviderPath
}
else {
    $outputRootFull = Resolve-PTCCFullPath -Path $OutputRoot
    $runFolderBase = Join-Path -Path $outputRootFull -ChildPath ((Get-Date).ToString('yyyyMMdd-HHmmss') + '_' + $env:COMPUTERNAME)
    $runFolder = $runFolderBase
    $suffix = 1
    while (Test-Path -LiteralPath $runFolder) {
        # A run started in the same second must not pick up another run's checkpoint.
        $suffix++
        $runFolder = $runFolderBase + '-' + $suffix
    }
    New-Item -Path $runFolder -ItemType Directory -Force -WhatIf:$false -Confirm:$false | Out-Null
}
$resultsPath = Join-Path -Path $runFolder -ChildPath 'CheckIn-Results.csv'
$checkpointPath = Join-Path -Path $runFolder -ChildPath 'CheckIn-Checkpoint.json'
$transcriptPath = Join-Path -Path $runFolder -ChildPath ('Transcript-' + (Get-Date).ToString('yyyyMMdd-HHmmss') + '.log')

$state = [ordered]@{ RunFolder = $runFolder; Created = (Get-Date).ToString('s'); Mode = $runMode; Versions = @($ScriptVersion); Completed = @(); Failed = @() }
if (Test-Path -LiteralPath $checkpointPath -PathType Leaf) {
    $saved = Get-Content -LiteralPath $checkpointPath -Raw | ConvertFrom-Json
    $savedNames = @($saved.PSObject.Properties.Name)
    if (-not ($savedNames -contains 'Mode')) {
        throw 'This run folder was made by version 1.1.0 or earlier, which did not record whether the run was a preview. Start a new run without -ResumeRunFolder; files already checked in are not found again, so nothing is done twice.'
    }
    if ([string]$saved.Mode -ne $runMode) {
        throw ('This run folder is from a ' + [string]$saved.Mode + ' run and this is a ' + $runMode + ' run. Start a new run without -ResumeRunFolder.')
    }
    $state.Created = [string]$saved.Created
    $state.Versions = @(@($saved.Versions) + $ScriptVersion | Select-Object -Unique)
    $state.Completed = @($saved.Completed)
    $state.Failed = @($saved.Failed)
}

$modeLine = 'PREVIEW -- changes nothing'
if ($isLive) { $modeLine = 'APPLY -- checks files in' }
$subwebText = 'yes'
if ($NoSubwebs) { $subwebText = 'no' }
#endregion Preflight

#region Main
$transcriptStarted = $false
$exitCode = 0
try {
    Start-Transcript -LiteralPath $transcriptPath -WhatIf:$false -Confirm:$false | Out-Null
    $transcriptStarted = $true

    Write-Information -MessageData "=== Invoke-PTCCOnPremCheckIn v$ScriptVersion ==="
    Write-Information -MessageData ('Mode             : ' + $modeLine)
    Write-Information -MessageData ('PowerShell       : ' + $PSVersionTable.PSVersion.ToString() + ' (' + $PSVersionTable.PSEdition + ')')
    Write-Information -MessageData ('Account          : ' + $runAccount)
    Write-Information -MessageData ('Computer         : ' + $env:COMPUTERNAME)
    Write-Information -MessageData 'Farm admin       : yes'
    Write-Information -MessageData ('Inputs           : ' + $inputs.Count + ' (' + $InputCsvPath + ')')
    Write-Information -MessageData ('Category         : ' + $Category + '; check-in type ' + $CheckInType + '; subwebs ' + $subwebText)
    Write-Information -MessageData ('Run folder       : ' + $runFolder)
    if ($Apply) { Write-Information -MessageData ('Approval         : ' + $script:ApprovalRefForRows) }
    if (@($state.Completed).Count -gt 0) { Write-Information -MessageData ('Resuming         : ' + @($state.Completed).Count + ' input(s) already completed') }

    if ($isLive -and -not $PSCmdlet.ShouldProcess(("$($inputs.Count) input URL(s) and their subwebs"), 'Check in checked-out and never-checked-in files')) {
        Write-Warning -Message 'Not confirmed. Nothing was changed.'
        exit 0
    }

    $seenWebs = New-Object -TypeName 'System.Collections.Generic.HashSet[string]' -ArgumentList ([System.StringComparer]::OrdinalIgnoreCase)
    $totals = [ordered]@{ Found = 0; CheckedIn = 0; TookOverAndCheckedIn = 0; WouldCheckIn = 0; TakenOverNotCheckedIn = 0; Failed = 0; InputErrors = 0; WebErrors = 0; ListErrors = 0 }
    $index = 0

    foreach ($row in $inputs) {
        $index++
        $url = $row.Url.Trim().TrimEnd('/')
        $nodeId = ''
        if ($hasNodeId) { $nodeId = [string]$row.NodeId }
        if ($state.Completed -contains $url) {
            Write-Information -MessageData "[$index/$($inputs.Count)] $url : already completed, skipped"
            continue
        }
        Write-Progress -Activity 'On-prem check-in' -Status $url -PercentComplete ([int](100 * ($index - 1) / $inputs.Count))
        $rows = New-Object -TypeName 'System.Collections.Generic.List[object]'
        $rootWeb = $null
        $assignment = Start-SPAssignment
        $inputProblems = 0
        $previewNote = ''
        try {
            $rootWeb = Get-SPWeb -Identity $url -AssignmentCollection $assignment -ErrorAction Stop
            $wantedPath = [uri]::UnescapeDataString(([uri]$url).AbsolutePath).TrimEnd('/')
            $actualPath = [uri]::UnescapeDataString($rootWeb.ServerRelativeUrl).TrimEnd('/')
            if ($actualPath -ne $wantedPath) {
                throw "URL resolved to a different web ($($rootWeb.Url)); check the input URL."
            }
            if ($rootWeb.Site.ReadOnly) {
                if ($isLive) {
                    throw 'The site collection is read-only (site lock or read-only content database). Make it writable, then rerun with -ResumeRunFolder.'
                }
                $previewNote = 'Site collection is read-only; check-in will fail until it is writable.'
                Write-Warning -Message "[$index/$($inputs.Count)] $url : $previewNote"
            }
            $queue = New-Object -TypeName 'System.Collections.Generic.Queue[string]'
            $queue.Enqueue($rootWeb.Url)
            while ($queue.Count -gt 0) {
                $webUrl = $queue.Dequeue()
                if (-not $seenWebs.Add($webUrl)) { continue }
                $web = $null
                try {
                    if ($webUrl -eq $rootWeb.Url) {
                        $web = $rootWeb
                    }
                    else {
                        $web = Get-SPWeb -Identity $webUrl -AssignmentCollection $assignment -ErrorAction Stop
                    }
                    # Collections are read through their get_ methods: PowerShell turns an
                    # exception thrown by a property getter into $null, which hides the cause.
                    foreach ($list in @($web.get_Lists())) {
                        $libName = ''
                        try {
                            $libName = $list.Title
                            if (Test-PTCCSkipList -List $list -IncludeSystem:$IncludeSystemLibraries) { continue }
                            $mode = Get-PTCCCheckInMode -List $list -Requested $CheckInType
                            $modeText = 'Major'
                            if ($mode -eq [Microsoft.SharePoint.SPCheckinType]::MinorCheckIn) { $modeText = 'Minor' }
                            $checkedOutIds = New-Object -TypeName 'System.Collections.Generic.HashSet[int]'

                            if ($Category -ne 'NeverCheckedIn') {
                                # Page through every item by ID (indexed) and collect checked-out files first.
                                $found = New-Object -TypeName 'System.Collections.Generic.List[object]'
                                $query = New-Object -TypeName Microsoft.SharePoint.SPQuery
                                $query.ViewAttributes = 'Scope="RecursiveAll"'
                                $query.Query = '<OrderBy Override="TRUE"><FieldRef Name="ID" /></OrderBy>'
                                $query.RowLimit = $PAGE_SIZE
                                do {
                                    $items = $list.GetItems($query)
                                    foreach ($item in $items) {
                                        if ($item.FileSystemObjectType -ne [Microsoft.SharePoint.SPFileSystemObjectType]::File) { continue }
                                        $file = $item.get_File()
                                        if ($null -ne $file -and $file.CheckOutType -ne [Microsoft.SharePoint.SPFile+SPCheckOutType]::None) {
                                            $holder = ''
                                            if ($null -ne $file.CheckedOutByUser) { $holder = $file.CheckedOutByUser.LoginName }
                                            $found.Add([pscustomobject]@{ Id = $item.ID; Url = $file.ServerRelativeUrl; Holder = $holder; Type = [string]$file.CheckOutType })
                                            [void]$checkedOutIds.Add([int]$item.ID)
                                        }
                                    }
                                    $query.ListItemCollectionPosition = $items.ListItemCollectionPosition
                                } while ($null -ne $query.ListItemCollectionPosition)

                                foreach ($f in $found) {
                                    $totals.Found++
                                    $result = Invoke-PTCCFileCheckIn -Web $web -List $list -ItemId $f.Id -DisplayUrl $f.Url -Mode $mode -Comment $comment -RunAccount $runAccount -PreviewNote $previewNote -Preview:(-not $isLive)
                                    $totals[$result[0]]++
                                    if ($FILE_PROBLEM_ACTIONS -contains $result[0]) { $inputProblems++ }
                                    $rows.Add((ConvertTo-PTCCResultRow -NodeId $nodeId -InputUrl $url -WebUrl $web.Url -Library $libName -FileUrl $result[2] -FileCategory 'CheckedOut' -HeldBy $f.Holder -CheckOutType $f.Type -Action $result[0] -CheckInMode $modeText -Message $result[1]))
                                }
                            }

                            if ($Category -ne 'CheckedOut' -and $list -is [Microsoft.SharePoint.SPDocumentLibrary]) {
                                foreach ($cof in @($list.get_CheckedOutFiles())) {
                                    if ($checkedOutIds.Contains([int]$cof.ListItemId)) { continue }
                                    $totals.Found++
                                    $displayUrl = '/' + ([string]$cof.DirName).Trim('/') + '/' + [string]$cof.LeafName
                                    $holder = ''
                                    if ($null -ne $cof.CheckedOutBy) { $holder = $cof.CheckedOutBy.LoginName }
                                    $result = Invoke-PTCCFileCheckIn -Web $web -List $list -ItemId $cof.ListItemId -DisplayUrl $displayUrl -Mode $mode -Comment $comment -RunAccount $runAccount -TakeOverFirst -CheckedOutFile $cof -PreviewNote $previewNote -Preview:(-not $isLive)
                                    $totals[$result[0]]++
                                    if ($FILE_PROBLEM_ACTIONS -contains $result[0]) { $inputProblems++ }
                                    $rows.Add((ConvertTo-PTCCResultRow -NodeId $nodeId -InputUrl $url -WebUrl $web.Url -Library $libName -FileUrl $result[2] -FileCategory 'NeverCheckedIn' -HeldBy $holder -CheckOutType 'NoCheckedInVersion' -Action $result[0] -CheckInMode $modeText -Message $result[1]))
                                }
                            }
                        }
                        catch {
                            $totals.ListErrors++
                            $inputProblems++
                            $rows.Add((ConvertTo-PTCCResultRow -NodeId $nodeId -InputUrl $url -WebUrl $web.Url -Library $libName -Action 'ListError' -Message $_.Exception.Message))
                            Write-Warning -Message "Library '$libName' on $($web.Url) : $($_.Exception.Message)"
                        }
                    }
                    if (-not $NoSubwebs) {
                        # Listed after the web's own libraries, so a failure here does not skip them.
                        foreach ($sub in @($web.get_Webs())) { $queue.Enqueue($sub.Url); $sub.Dispose() }
                    }
                }
                catch {
                    $totals.WebErrors++
                    $inputProblems++
                    [void]$seenWebs.Remove($webUrl)
                    $rows.Add((ConvertTo-PTCCResultRow -NodeId $nodeId -InputUrl $url -WebUrl $webUrl -Action 'WebError' -Message $_.Exception.Message))
                    Write-Warning -Message "Web $webUrl : $($_.Exception.Message)"
                }
                finally {
                    if ($null -ne $web -and -not [object]::ReferenceEquals($web, $rootWeb)) { $web.Dispose() }
                }
            }
            if ($inputProblems -eq 0) {
                $state.Completed = @($state.Completed) + $url
                $state.Failed = @($state.Failed | Where-Object { $_ -ne $url })
                Write-Information -MessageData ("[$index/$($inputs.Count)] $url : " + $rows.Count + ' file(s)')
            }
            else {
                $state.Failed = @(@($state.Failed) + $url | Sort-Object -Unique)
                Write-Warning -Message ("[$index/$($inputs.Count)] $url : " + $inputProblems + ' problem(s) (failed files, web or library errors); the input stays failed and is retried with -ResumeRunFolder')
            }
        }
        catch {
            $totals.InputErrors++
            $state.Failed = @(@($state.Failed) + $url | Sort-Object -Unique)
            $errText = $_.Exception.Message
            if ($errText -match 'Cannot find an SPWeb|Cannot find an SPSite|ccess denied|ccess is denied') {
                $errText = $errText + ' Check the URL, that this account has shell access to the content database (Add-SPShellAdmin -Database), and Full Control on the web application (user policy).'
            }
            $rows.Add((ConvertTo-PTCCResultRow -NodeId $nodeId -InputUrl $url -Action 'InputError' -Message $errText))
            Write-Warning -Message "[$index/$($inputs.Count)] $url : $errText"
        }
        finally {
            if ($null -ne $rootWeb) { $rootWeb.Dispose() }
            Stop-SPAssignment -SemiGlobal $assignment
        }
        if ($rows.Count -gt 0) {
            Invoke-PTCCWithWriteRetry -Description 'the results CSV' -Action {
                $rows | Export-Csv -LiteralPath $resultsPath -Append -NoTypeInformation -Encoding UTF8 -WhatIf:$false -Confirm:$false
            }
        }
        $state.Versions = @(@($state.Versions) + $ScriptVersion | Select-Object -Unique)
        Write-PTCCCheckpoint -Path $checkpointPath -State $state
    }
    Write-Progress -Activity 'On-prem check-in' -Completed

    Write-Information -MessageData ''
    Write-Information -MessageData '=== Run summary ==='
    foreach ($k in $totals.Keys) { Write-Information -MessageData ('  {0,-22} {1}' -f $k, $totals[$k]) }
    Write-Information -MessageData ('Inputs completed : ' + @($state.Completed).Count + ' of ' + $inputs.Count)
    if (@($state.Failed).Count -gt 0) { Write-Warning -Message ("$(@($state.Failed).Count) input(s) failed; rerun with -ResumeRunFolder `"$runFolder`" to retry them.") }
    if ($totals.TakenOverNotCheckedIn -gt 0) { Write-Warning -Message ("$($totals.TakenOverNotCheckedIn) file(s) were taken over but could not be checked in; they are now checked out to $runAccount. See the Message column, fix the cause, then rerun with -ResumeRunFolder `"$runFolder`".") }
    if (-not $isLive) { Write-Information -MessageData 'Preview only: nothing was changed. Review the results CSV, then start a new run with -Apply -ApprovalReference.' }
    Write-Information -MessageData ('Results CSV      : ' + $resultsPath)
    Write-Information -MessageData ('Checkpoint       : ' + $checkpointPath)
    Write-Information -MessageData 'The results file names the users who held each file; treat it as internal.'

    $problems = $totals.Failed + $totals.TakenOverNotCheckedIn + $totals.InputErrors + $totals.WebErrors + $totals.ListErrors
    if ($problems -gt 0) { $exitCode = 1 }
}
finally {
    Write-Progress -Activity 'On-prem check-in' -Completed
    if ($transcriptStarted) {
        try { Stop-Transcript | Out-Null } catch { Write-Verbose -Message 'Transcript was already stopped.' }
    }
}
#endregion Main

exit $exitCode
# End of Script.
