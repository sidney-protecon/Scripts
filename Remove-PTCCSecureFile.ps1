#Requires -Version 5.1

<#
.SYNOPSIS
    Securely deletes a file using Sysinternals SDelete after it has been uploaded.

.DESCRIPTION
    Wraps Sysinternals SDelete (sdelete64.exe) to overwrite and remove a specified
    file so that it cannot be recovered by standard undelete or forensic tools.
    Intended for use after a file has been uploaded to Microsoft Teams (or any
    other destination) and needs to be purged from local disk.

    The script will:
      - Validate SDelete is present (or download it if -AutoDownloadSDelete is used)
      - Validate the target file exists
      - Optionally verify a SHA256 hash before deletion, as a sanity check that
        the file on disk still matches what was uploaded
      - Run SDelete with a configurable pass count
      - Log all actions and support -WhatIf

.PARAMETER Path
    Full path to the file to securely delete.

.PARAMETER SDeletePath
    Path to sdelete64.exe. Defaults to a Tools\Sysinternals subfolder under the
    script directory. If not found there, falls back to PATH. Candidates under 10 KB or
    App Execution Alias links (WindowsApps) are rejected and logged.

.PARAMETER Passes
    Number of overwrite passes SDelete performs. Default is 3.

.PARAMETER ExpectedHash
    Optional SHA256 hash to verify against the file before deleting it. If provided
    and the hash does not match, the script aborts without deleting.

.PARAMETER AutoDownloadSDelete
    If specified and SDelete cannot be found, downloads the Sysinternals Suite zip
    and extracts sdelete64.exe. Requires internet access to live.sysinternals.com.

.PARAMETER LogPath
    Folder to write the log file to. Defaults to a Logs folder under the current folder
    (created if missing).

.PARAMETER Version
    Prints the script version and exits without doing any work. Alias: -v.

.EXAMPLE
    .\Remove-PTCCSecureFile.ps1 -Path 'D:\Archive\Project-Cleanup.7z' -WhatIf

    Shows what would happen without deleting anything.

.EXAMPLE
    .\Remove-PTCCSecureFile.ps1 -Path 'D:\Archive\Project-Cleanup.7z' -Passes 3 -Confirm:$false

    Securely deletes the file with 3 overwrite passes, no confirmation prompt.

.EXAMPLE
    .\Remove-PTCCSecureFile.ps1 -Path '.\Project-Cleanup.7z' -ExpectedHash 'ABCDEF...' -Passes 7

    Verifies the file hash matches before securely deleting with 7 passes.

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 or PowerShell 7 (Windows; Sysinternals SDelete)

    Changelog
    2.0.0 (2026-12-09) Renamed from Remove-SecureFile.ps1 (ProteconCorp, LLC naming); client paths
                       removed from the examples. Bug fixes: the target path was passed to SDelete
                       unquoted through Start-Process, so a path with spaces reached SDelete as
                       several separate paths (the file was not deleted, and the pieces could match
                       other paths); it is now quoted. The SDelete lookup's Test-Path/Get-Item reads
                       now run with WhatIf off, like the script's other read-only lookups
                       (precaution: the ambient $WhatIfPreference issue fixed in 1.1.3 for the
                       target file). App Execution Alias links (WindowsApps) are rejected like small
                       stubs, and every rejected candidate is logged. -Version/-v now works without
                       -Path (parameter sets). Log folder default moved from the script's folder
                       (the Scripts repo) to .\Logs under the current folder. Write-PTCCLog (was
                       Write-Log, which shadows a built-in name) writes INFO/SUCCESS/ERROR to the
                       information stream instead of the output pipeline. Labelled attribution
                       block. Deletion steps and guards unchanged.
    1.2.1 (2026-08-07) -AutoDownloadSDelete -WhatIf no longer fails with "SDelete not found"; the
                       dry run reports that SDelete would be downloaded.
    1.2.0              Rejects App Execution Alias stubs (files under 10 KB).
    1.1.4              Removed an orphaned catch block.
    1.1.3              Local $WhatIfPreference override around Resolve-Path, Get-Item and
                       Get-FileHash (they read the ambient preference and returned nothing).
    1.1.1-1.1.2        -WhatIf no longer skips log writes; invalid -WhatIf:$false removed.
    1.1.0              EULA handled through the HKCU\Software\Sysinternals registry value (SDelete
                       has no -accepteula switch); -q added.

    IMPORTANT: SDelete's EULA gate is a per-user registry setting, not a
    command-line flag. If EulaAccepted is not set for the account SDelete runs
    as (the interactive user, the WinRM/remote session identity, or the
    scheduled task account), SDelete will block waiting on a GUI dialog that
    has no way to appear in a headless/remote context. This script sets that
    registry value for the current user context before running SDelete.

    SDelete overwrites file contents before removing the directory entry, but on
    SSDs with wear-leveling, TRIM, or on volumes with Storage Spaces / ReFS / some
    SAN-backed disks, physical overwrite guarantees are weaker than on classic
    spinning disks. Treat this as best-effort secure deletion, not a cryptographic
    guarantee, and rely on encryption at rest for genuinely sensitive data.
    Per Microsoft, SDelete still implements the DoD 5220.22-M standard rather
    than the newer NIST SP 800-88 Rev.1 guidance; if compliance requirements
    specifically mandate NIST 800-88, SDelete alone may not satisfy them.

    Runs in Windows PowerShell 5.1 and PowerShell 7; no PS7-only syntax used.
#>

[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High', DefaultParameterSetName = 'Run')]
param(
    [Parameter(Mandatory, Position = 0, ParameterSetName = 'Run')]
    [ValidateNotNullOrEmpty()]
    [string]$Path,

    [Parameter(ParameterSetName = 'Run')]
    [string]$SDeletePath,

    [Parameter(ParameterSetName = 'Run')]
    [ValidateRange(1, 35)]
    [int]$Passes = 3,

    [Parameter(ParameterSetName = 'Run')]
    [ValidatePattern('^([0-9A-Fa-f]{64})?$')]
    [string]$ExpectedHash,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$AutoDownloadSDelete,

    [Parameter(ParameterSetName = 'Run')]
    [string]$LogPath,

    [Parameter(Mandatory, ParameterSetName = 'Version')]
    [Alias('v')]
    [switch]$Version
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (-not $PSBoundParameters.ContainsKey('InformationAction')) { $InformationPreference = 'Continue' }

$ScriptName = 'Remove-PTCCSecureFile'
$ScriptVersion = '2.0.0'

if ($Version) {
    Write-Output "$ScriptName $ScriptVersion"
    return
}

Write-Information -MessageData "$ScriptName version $ScriptVersion"

# ----------------------------------------------------------------------------
# Setup
# ----------------------------------------------------------------------------
$ScriptDir = Split-Path -Parent -Path $MyInvocation.MyCommand.Path
if ([string]::IsNullOrWhiteSpace($ScriptDir)) {
    $ScriptDir = (Get-Location).Path
}

if ([string]::IsNullOrWhiteSpace($LogPath)) {
    $LogPath = Join-Path -Path (Get-Location).ProviderPath -ChildPath 'Logs'
}
$LogPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($LogPath)

if (-not (Test-Path -LiteralPath $LogPath)) {
    # -WhatIf:$false: log setup is not the destructive action this script gates,
    # and must always happen so -WhatIf dry runs actually produce a log to review.
    New-Item -ItemType Directory -Path $LogPath -Force -WhatIf:$false | Out-Null
}

$TimeStamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$LogFile = Join-Path -Path $LogPath -ChildPath "Remove-PTCCSecureFile_$TimeStamp.log"

function Write-PTCCLog {
    param(
        [Parameter(Mandatory)]
        [string]$Message,

        [ValidateSet('INFO', 'WARN', 'ERROR', 'SUCCESS')]
        [string]$Level = 'INFO'
    )

    $line = "[{0}] [{1}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message

    if ($Level -eq 'WARN') { Write-Warning -Message $line } else { Write-Information -MessageData $line }

    # -WhatIf:$false: without this, Add-Content inherits the script's $WhatIfPreference
    # and silently no-ops, meaning a -WhatIf dry run would produce zero log output.
    Add-Content -LiteralPath $LogFile -Value $line -Encoding UTF8 -WhatIf:$false
}

Write-PTCCLog -Level INFO -Message "Starting $ScriptName v$ScriptVersion"
Write-PTCCLog -Level INFO -Message "Target file: $Path"
Write-PTCCLog -Level INFO -Message "Passes: $Passes"

# ----------------------------------------------------------------------------
# Resolve target file
# ----------------------------------------------------------------------------
$resolvedPath = $null
$originalWhatIfPreference = $WhatIfPreference
try {
    # Some provider-backed cmdlets (Resolve-Path, Get-Item, Get-FileHash) check the
    # ambient $WhatIfPreference variable internally during path resolution, even
    # though they expose no -WhatIf parameter of their own. Since this script's
    # own -WhatIf sets that variable script-wide, these read-only lookups can
    # silently short-circuit unless we locally suppress it here.
    $WhatIfPreference = $false
    $resolvedPath = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).ProviderPath
}
catch {
    Write-PTCCLog -Level ERROR -Message "File not found: $Path"
    throw "File not found: $Path"
}
finally {
    $WhatIfPreference = $originalWhatIfPreference
}

$fileInfo = $null
$originalWhatIfPreference = $WhatIfPreference
try {
    $WhatIfPreference = $false
    $fileInfo = Get-Item -LiteralPath $resolvedPath
}
finally {
    $WhatIfPreference = $originalWhatIfPreference
}
Write-PTCCLog -Level INFO -Message "Resolved path: $resolvedPath ($($fileInfo.Length) bytes)"

# ----------------------------------------------------------------------------
# Optional hash verification before destructive action
# ----------------------------------------------------------------------------
# Force to a plain string. Some provider objects (e.g. cloud-sync placeholder
# paths) can behave inconsistently as collection-like objects downstream, and
# under Set-StrictMode this can surface as confusing "property not found" errors.
$resolvedPath = [string]$resolvedPath

# Warn if this looks like an un-hydrated cloud placeholder (OneDrive Files On-Demand,
# etc.) - the FILE_ATTRIBUTE_OFFLINE bit (0x1000) indicates the content isn't fully
# downloaded locally yet. Hashing such a file forces a download and can be very slow
# or behave unexpectedly for a multi-gigabyte file.
$offlineAttributeBit = 0x1000
if (([int]$fileInfo.Attributes -band $offlineAttributeBit) -eq $offlineAttributeBit) {
    Write-PTCCLog -Level WARN -Message "File appears to be a cloud placeholder not fully downloaded locally (FILE_ATTRIBUTE_OFFLINE set). Hashing will force a full download and may take a long time for a $($fileInfo.Length) byte file."
}

if (-not [string]::IsNullOrWhiteSpace($ExpectedHash)) {
    Write-PTCCLog -Level INFO -Message "Computing SHA256 hash. This may take a while for a large file."
    $originalWhatIfPreference = $WhatIfPreference
    try {
        # Read-only operation. Get-FileHash has no -WhatIf parameter (confirmed
        # against current docs), but its internal path resolution still checks
        # the ambient $WhatIfPreference variable and will silently return nothing
        # if it's $true, so it's suppressed locally here rather than passed as a
        # parameter.
        $WhatIfPreference = $false
        $hashResult = Get-FileHash -LiteralPath $resolvedPath -Algorithm SHA256 -ErrorAction Stop
    }
    catch {
        Write-PTCCLog -Level ERROR -Message "Failed to compute hash: $($_.Exception.Message)"
        throw
    }
    finally {
        $WhatIfPreference = $originalWhatIfPreference
    }

    if ($null -eq $hashResult -or [string]::IsNullOrWhiteSpace($hashResult.Hash)) {
        Write-PTCCLog -Level ERROR -Message "Get-FileHash returned no usable result for $resolvedPath."
        throw "Unable to compute a hash for the target file - aborting before any deletion."
    }

    $actualHash = $hashResult.Hash
    if ($actualHash -ne $ExpectedHash.ToUpperInvariant()) {
        Write-PTCCLog -Level ERROR -Message "Hash mismatch. Expected: $ExpectedHash Actual: $actualHash"
        throw "Hash mismatch - refusing to delete. This file may not be the one that was uploaded."
    }
    Write-PTCCLog -Level SUCCESS -Message "Hash verified: $actualHash"
}
else {
    Write-PTCCLog -Level WARN -Message "No -ExpectedHash supplied; skipping upload/content verification. Confirm the upload finished successfully before proceeding."
}

# ----------------------------------------------------------------------------
# Locate or fetch SDelete
# ----------------------------------------------------------------------------
function Test-ValidSDelete {
    param([string]$CandidatePath)

    if ([string]::IsNullOrWhiteSpace($CandidatePath)) { return $false }

    # Read-only lookups: Test-Path/Get-Item read the ambient $WhatIfPreference during path
    # resolution and return nothing under -WhatIf, so it is switched off for these reads only.
    $WhatIfPreference = $false
    if (-not (Test-Path -LiteralPath $CandidatePath -PathType Leaf)) { return $false }
    try {
        $item = Get-Item -LiteralPath $CandidatePath -Force -ErrorAction Stop
        # A 0-byte file is either a broken download or (as seen in practice) a
        # Microsoft Store App Execution Alias stub that never actually runs the
        # real tool. Real sdelete/sdelete64 binaries are on the order of a few
        # hundred KB. 10KB is a deliberately generous floor to avoid false
        # negatives while still catching obvious stubs.
        if ($item.Length -lt 10KB) {
            Write-PTCCLog -Level WARN -Message "Rejected SDelete candidate (under 10 KB, likely an alias stub or broken download): $CandidatePath"
            return $false
        }
        $isReparse = ([int]$item.Attributes -band [int][System.IO.FileAttributes]::ReparsePoint) -ne 0
        if ($isReparse -and $item.FullName -match '\\WindowsApps\\') {
            Write-PTCCLog -Level WARN -Message "Rejected SDelete candidate (App Execution Alias link): $CandidatePath"
            return $false
        }
        return $true
    }
    catch {
        Write-PTCCLog -Level WARN -Message "Rejected SDelete candidate (cannot be read): $CandidatePath"
        return $false
    }
}

function Find-SDelete {
    param([string]$PreferredPath)

    if (-not [string]::IsNullOrWhiteSpace($PreferredPath) -and (Test-ValidSDelete -CandidatePath $PreferredPath)) {
        return [string]$ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($PreferredPath)
    }

    $defaultLocal = Join-Path -Path $ScriptDir -ChildPath 'Tools\Sysinternals\sdelete64.exe'
    if (Test-ValidSDelete -CandidatePath $defaultLocal) {
        return $defaultLocal
    }

    $onPath = Get-Command -Name 'sdelete64.exe' -ErrorAction SilentlyContinue
    if ($onPath -and (Test-ValidSDelete -CandidatePath $onPath.Source)) {
        return $onPath.Source
    }

    $onPath32 = Get-Command -Name 'sdelete.exe' -ErrorAction SilentlyContinue
    if ($onPath32 -and (Test-ValidSDelete -CandidatePath $onPath32.Source)) {
        return $onPath32.Source
    }

    return $null
}

$sdelete = Find-SDelete -PreferredPath $SDeletePath

if (-not $sdelete) {
    Write-PTCCLog -Level WARN -Message "No valid SDelete binary found (checked -SDeletePath, .\Tools\Sysinternals\, and PATH). Any candidate under 10KB was treated as an invalid stub, e.g. a Microsoft Store App Execution Alias placeholder, and rejected."
}

$sdeleteWouldBeDownloaded = $false

if (-not $sdelete -and $AutoDownloadSDelete) {
    if ($PSCmdlet.ShouldProcess('Sysinternals Suite', 'Download and extract SDelete')) {
        $downloadDir = Join-Path -Path $ScriptDir -ChildPath 'Tools\Sysinternals'
        New-Item -ItemType Directory -Path $downloadDir -Force | Out-Null
        $zipPath = Join-Path -Path $downloadDir -ChildPath 'SysinternalsSuite.zip'

        try {
            Write-PTCCLog -Level INFO -Message "Downloading Sysinternals Suite to $zipPath"
            [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
            Invoke-WebRequest -Uri 'https://download.sysinternals.com/files/SysinternalsSuite.zip' -OutFile $zipPath -UseBasicParsing
            Expand-Archive -Path $zipPath -DestinationPath $downloadDir -Force
            Remove-Item -LiteralPath $zipPath -Force
            $sdelete = Find-SDelete -PreferredPath $null
            if ($sdelete) {
                Write-PTCCLog -Level SUCCESS -Message "SDelete downloaded to $sdelete"
            }
            else {
                Write-PTCCLog -Level ERROR -Message "Download completed but no valid sdelete64.exe/sdelete.exe was found afterward in $downloadDir."
            }
        }
        catch {
            Write-PTCCLog -Level ERROR -Message "Failed to download Sysinternals Suite: $($_.Exception.Message)"
        }
    }
    else {
        # -WhatIf: downloading is itself a side effect, so it's correctly skipped
        # here by ShouldProcess. Don't hard-fail the rest of the dry run just
        # because $sdelete is still null as a result - report what would happen
        # instead, consistent with how the delete step itself is reported below.
        $sdeleteWouldBeDownloaded = $true
        Write-PTCCLog -Level INFO -Message "WhatIf: would download Sysinternals Suite and extract SDelete to .\Tools\Sysinternals\"
    }
}

if (-not $sdelete -and -not $sdeleteWouldBeDownloaded) {
    Write-PTCCLog -Level ERROR -Message "sdelete64.exe not found. Place it in .\Tools\Sysinternals\, add it to PATH, pass -SDeletePath, or re-run with -AutoDownloadSDelete."
    throw "SDelete not found."
}

if ($sdelete) {
    Write-PTCCLog -Level INFO -Message "Using SDelete: $sdelete"
}
else {
    Write-PTCCLog -Level INFO -Message "WhatIf: SDelete is not yet present but would be downloaded and used for the delete step."
}

# ----------------------------------------------------------------------------
# Secure delete
# ----------------------------------------------------------------------------
$targetDescription = "$resolvedPath (secure overwrite x$Passes, then delete)"

if ($PSCmdlet.ShouldProcess($resolvedPath, "Securely delete with $Passes overwrite pass(es) via SDelete")) {

    # SDelete has no -accepteula command-line switch. EULA acceptance is a
    # per-user registry setting; pre-seed it so an unattended/WinRM run cannot
    # block on a GUI dialog that has no way to be shown or dismissed remotely.
    try {
        $eulaKeyPath = 'HKCU:\Software\Sysinternals'
        if (-not (Test-Path -LiteralPath $eulaKeyPath)) {
            New-Item -Path $eulaKeyPath -Force | Out-Null
        }
        New-ItemProperty -Path $eulaKeyPath -Name 'EulaAccepted' -Value 1 -PropertyType DWord -Force | Out-Null
        Write-PTCCLog -Level INFO -Message "Confirmed SDelete EULA acceptance in registry for current user."
    }
    catch {
        Write-PTCCLog -Level WARN -Message "Could not pre-set EULA registry key: $($_.Exception.Message). If this is the first run for this user/account, SDelete may block on a GUI prompt."
    }

    # -p N          : number of overwrite passes
    # -q            : quiet mode
    # -nobanner     : suppress SDelete's own banner in output
    # Start-Process joins -ArgumentList with spaces and does not quote, so the target path is
    # quoted here (a path with spaces would otherwise reach SDelete as several arguments).
    $sdeleteArgs = @(
        '-p', [string]$Passes
        '-q'
        '-nobanner'
        ('"{0}"' -f $resolvedPath)
    )

    try {
        Write-PTCCLog -Level INFO -Message "Invoking: `"$sdelete`" $($sdeleteArgs -join ' ')"

        $proc = Start-Process -FilePath $sdelete -ArgumentList $sdeleteArgs -NoNewWindow -Wait -PassThru `
            -RedirectStandardOutput (Join-Path -Path $LogPath -ChildPath "sdelete_stdout_$TimeStamp.log") `
            -RedirectStandardError (Join-Path -Path $LogPath -ChildPath "sdelete_stderr_$TimeStamp.log")

        if ($proc.ExitCode -ne 0) {
            Write-PTCCLog -Level ERROR -Message "SDelete exited with code $($proc.ExitCode). Check sdelete_stderr_$TimeStamp.log."
            throw "SDelete failed with exit code $($proc.ExitCode)."
        }

        if (Test-Path -LiteralPath $resolvedPath) {
            Write-PTCCLog -Level ERROR -Message "File still present after SDelete reported success: $resolvedPath"
            throw "File still exists after secure delete attempt."
        }

        Write-PTCCLog -Level SUCCESS -Message "Securely deleted: $resolvedPath"
    }
    catch {
        Write-PTCCLog -Level ERROR -Message "Secure delete failed: $($_.Exception.Message)"
        throw
    }
}
else {
    Write-PTCCLog -Level INFO -Message "WhatIf: would have securely deleted $targetDescription"
}

# ----------------------------------------------------------------------------
# Summary banner
# ----------------------------------------------------------------------------
Write-PTCCLog -Level INFO -Message "$ScriptName v$ScriptVersion run complete. Log: $LogFile"

# End of Script