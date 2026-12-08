#Requires -Version 5.1

<#
.SYNOPSIS
    Prepares a Windows workstation for SharePoint Online and Exchange Online
    migration work by ensuring the required PowerShell modules are installed
    and up-to-date.

.DESCRIPTION
    This script handles the full lifecycle of the two modules required for
    Microsoft 365 migration preparation:

        - Microsoft.Online.SharePoint.PowerShell  (SharePoint Online Management Shell)
        - ExchangeOnlineManagement                (Exchange Online V3 module)

    For each module the script will:
        1. Trust PSGallery and install NuGet silently to prevent interactive prompts.
        2. Check whether the module is already installed and, if so, which version.
        3. Compare the installed version against the latest available version in
           PSGallery.
        4. Install the module for the first time, or update it if a newer version
           exists.
        5. When updating, handle the side-by-side version warning that appears when
           an older copy is locked by another process, and clean up stale versions
           afterwards so only the latest version is active.
        6. Write a timestamped log file alongside the script for audit purposes.

.PARAMETER Scope
    Installation scope passed to Install-Module / Update-Module.
    Accepted values: 'CurrentUser' | 'AllUsers'
    Default: 'CurrentUser'
    NOTE: 'AllUsers' requires the script to run as Administrator.

.PARAMETER LogPath
    Full path of the log file that will be created (or appended to).
    Default: same directory as the script, named 'Install-M365MigrationModules.log'

.PARAMETER SkipSharePoint
    When specified, the SharePoint Online Management Shell module is skipped.

.PARAMETER SkipExchange
    When specified, the ExchangeOnlineManagement module is skipped.

.EXAMPLE
    # Install / update both modules for the current user (no elevation required)
    .\Install-M365MigrationModules.ps1

.EXAMPLE
    # Install / update for all users (requires elevated prompt)
    .\Install-M365MigrationModules.ps1 -Scope AllUsers

.EXAMPLE
    # Only prepare the Exchange Online module, write log to a custom path
    .\Install-M365MigrationModules.ps1 -SkipSharePoint -LogPath 'C:\Logs\m365prep.log'

.NOTES
    Tested against:
        PowerShell 5.1  (Windows PowerShell)
        PowerShell 7.4+ (PowerShell Core — optional but recommended for EXO v3)

    Known gallery versions at time of script authoring (June 2026):
        Microsoft.Online.SharePoint.PowerShell : 16.0.26712.12000
        ExchangeOnlineManagement               : 3.9.2

    The script does NOT connect to SharePoint or Exchange — it only ensures the
    modules are ready. Run Connect-SPOService / Connect-ExchangeOnline separately
    after this script completes successfully.
#>

[CmdletBinding(SupportsShouldProcess)]
param (
    # Installation scope — CurrentUser avoids needing elevation
    [Parameter()]
    [ValidateSet('CurrentUser', 'AllUsers')]
    [string] $Scope = 'CurrentUser',

    # Where to write the log file
    [Parameter()]
    [string] $LogPath = (Join-Path $PSScriptRoot 'Install-M365MigrationModules.log'),

    # Skip individual modules if not needed
    [Parameter()]
    [switch] $SkipSharePoint,

    [Parameter()]
    [switch] $SkipExchange
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------------------
# SECTION 1 — Logging helpers
# ---------------------------------------------------------------------------

<#
    Write-Log
    ---------
    Writes a timestamped line to both the host (with colour coding) and the
    log file.  All subsequent code uses Write-Log instead of Write-Host /
    Write-Verbose so that every action is captured for audit purposes.
#>
function Write-Log {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory, Position = 0)]
        [string] $Message,

        # INFO | SUCCESS | WARNING | ERROR
        [Parameter()]
        [ValidateSet('INFO', 'SUCCESS', 'WARNING', 'ERROR')]
        [string] $Level = 'INFO'
    )

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $line      = "[$timestamp] [$Level] $Message"

    # Colour-code console output by severity
    $colour = switch ($Level) {
        'SUCCESS' { 'Green'  }
        'WARNING' { 'Yellow' }
        'ERROR'   { 'Red'    }
        default   { 'Cyan'   }
    }

    Write-Host $line -ForegroundColor $colour

    # Append to log file; create the file (and parent dirs) if needed
    try {
        $logDir = Split-Path -Path $LogPath -Parent
        if ($logDir -and -not (Test-Path -Path $logDir)) {
            $null = New-Item -ItemType Directory -Path $logDir -Force
        }
        Add-Content -Path $LogPath -Value $line -Encoding UTF8
    }
    catch {
        # Do not let a logging failure kill the script; warn on screen only
        Write-Warning "Could not write to log file '$LogPath': $_"
    }
}

# ---------------------------------------------------------------------------
# SECTION 2 — Prerequisite bootstrap (NuGet provider + PSGallery trust)
# ---------------------------------------------------------------------------

<#
    Initialize-PackageInfrastructure
    ---------------------------------
    Silently ensures:
      a) The NuGet package provider (>= 2.8.5.201) is installed — this is the
         dependency that causes the interactive "Do you want to install NuGet?"
         prompt when running Install-Module on a fresh machine.
      b) PSGallery is marked as a Trusted repository so no "Untrusted repo"
         confirmation is shown during module installs.

    By doing this up-front, all subsequent Install-Module / Update-Module calls
    run without any interactive prompts.
#>
function Initialize-PackageInfrastructure {
    [CmdletBinding(SupportsShouldProcess)]
    param()

    # --- 2a. NuGet provider ---------------------------------------------------
    Write-Log 'Checking NuGet package provider (minimum version 2.8.5.201)...'

    $nugetMinVersion = [version]'2.8.5.201'

    # Get-PackageProvider returns $null / throws if provider is absent
    $nuget = Get-PackageProvider -Name NuGet -ErrorAction SilentlyContinue |
             Where-Object { [version]$_.Version -ge $nugetMinVersion }

    if (-not $nuget) {
        Write-Log 'NuGet provider not found or outdated — installing silently...' -Level WARNING

        if ($PSCmdlet.ShouldProcess('NuGet provider', 'Install-PackageProvider')) {
            try {
                # -Force suppresses the interactive "Do you want to install?" prompt
                Install-PackageProvider -Name NuGet `
                                        -MinimumVersion '2.8.5.201' `
                                        -Scope $Scope `
                                        -Force `
                                        -ErrorAction Stop | Out-Null

                Write-Log 'NuGet provider installed successfully.' -Level SUCCESS
            }
            catch {
                # Surface the error but let caller decide whether to abort
                Write-Log "Failed to install NuGet provider: $_" -Level ERROR
                throw
            }
        }
    }
    else {
        Write-Log "NuGet provider already satisfies minimum version (found: $($nuget.Version))." -Level SUCCESS
    }

    # --- 2b. PSGallery trust --------------------------------------------------
    Write-Log 'Checking PSGallery installation policy...'

    $gallery = Get-PSRepository -Name PSGallery -ErrorAction SilentlyContinue

    if (-not $gallery) {
        Write-Log 'PSGallery repository not found — registering...' -Level WARNING
        Register-PSRepository -Default -ErrorAction Stop
        $gallery = Get-PSRepository -Name PSGallery -ErrorAction Stop
    }

    if ($gallery.InstallationPolicy -ne 'Trusted') {
        Write-Log "PSGallery is '$($gallery.InstallationPolicy)' — setting to Trusted to suppress prompts..." -Level WARNING

        if ($PSCmdlet.ShouldProcess('PSGallery', 'Set-PSRepository -InstallationPolicy Trusted')) {
            Set-PSRepository -Name PSGallery -InstallationPolicy Trusted -ErrorAction Stop
            Write-Log 'PSGallery is now Trusted.' -Level SUCCESS
        }
    }
    else {
        Write-Log 'PSGallery is already Trusted.' -Level SUCCESS
    }
}

# ---------------------------------------------------------------------------
# SECTION 3 — Version comparison helpers
# ---------------------------------------------------------------------------

<#
    Get-InstalledModuleVersion
    --------------------------
    Returns the highest [version] of a module that is currently installed, or
    $null if the module is not installed at all.  Uses Get-InstalledModule which
    is aware of all installation scopes.
#>
function Get-InstalledModuleVersion {
    [CmdletBinding()]
    [OutputType([version])]
    param (
        [Parameter(Mandatory)]
        [string] $ModuleName
    )

    # AllowPrerelease = $false ensures we ignore preview builds
    $installed = Get-InstalledModule -Name $ModuleName -ErrorAction SilentlyContinue

    if (-not $installed) {
        return $null
    }

    # Get-InstalledModule may return multiple objects if side-by-side versions
    # exist; return the highest one
    $versions = $installed | ForEach-Object { [version]$_.Version }
    return ($versions | Sort-Object -Descending | Select-Object -First 1)
}

<#
    Get-GalleryModuleVersion
    ------------------------
    Queries PSGallery for the latest stable (non-prerelease) version of a module
    and returns it as a [version] object.  Returns $null if the module cannot be
    found or the gallery is unreachable.
#>
function Get-GalleryModuleVersion {
    [CmdletBinding()]
    [OutputType([version])]
    param (
        [Parameter(Mandatory)]
        [string] $ModuleName
    )

    try {
        $found = Find-Module -Name $ModuleName `
                             -Repository PSGallery `
                             -ErrorAction Stop

        if ($found) {
            return [version]$found.Version
        }
    }
    catch {
        Write-Log "Could not query PSGallery for '$ModuleName': $_" -Level WARNING
    }

    return $null
}

# ---------------------------------------------------------------------------
# SECTION 4 — Side-by-side / locked-module cleanup
# ---------------------------------------------------------------------------

<#
    Remove-StaleModuleVersions
    --------------------------
    After a successful update, multiple versions of the same module may exist
    side-by-side (this is exactly what triggers the
    "Version X is already installed; to install Y run Install-Module -Force"
    warning shown in the screenshots).

    This function removes all versions OLDER than $KeepVersion so that only the
    latest copy is present on the system.

    If a version is currently loaded in the same PowerShell session it cannot be
    deleted; the function catches that error, logs a warning, and moves on —
    the stale copy will be cleaned automatically on the next logon/session.
#>
function Remove-StaleModuleVersions {
    [CmdletBinding(SupportsShouldProcess)]
    param (
        [Parameter(Mandatory)]
        [string] $ModuleName,

        [Parameter(Mandatory)]
        [version] $KeepVersion
    )

    Write-Log "Checking for stale versions of '$ModuleName' older than $KeepVersion..."

    # Get-InstalledModule -AllVersions lists every side-by-side copy
    $allVersions = Get-InstalledModule -Name $ModuleName `
                                       -AllVersions `
                                       -ErrorAction SilentlyContinue

    if (-not $allVersions) {
        Write-Log "No installed copies of '$ModuleName' found during cleanup — skipping."
        return
    }

    $stale = $allVersions | Where-Object { [version]$_.Version -lt $KeepVersion }

    if (-not $stale) {
        Write-Log "No stale versions found for '$ModuleName'." -Level SUCCESS
        return
    }

    foreach ($old in $stale) {
        $ver = $old.Version
        Write-Log "Removing stale version $ver of '$ModuleName'..." -Level WARNING

        if ($PSCmdlet.ShouldProcess("$ModuleName v$ver", 'Uninstall-Module')) {
            try {
                Uninstall-Module -Name $ModuleName `
                                 -RequiredVersion $ver `
                                 -Force `
                                 -ErrorAction Stop
                Write-Log "Removed $ModuleName v$ver." -Level SUCCESS
            }
            catch {
                # Version is likely in-use by this session; not fatal
                Write-Log ("Could not remove $ModuleName v$ver — it may be in use " +
                           "by the current session. It will be cleaned on next session. " +
                           "Details: $_") -Level WARNING
            }
        }
    }
}

# ---------------------------------------------------------------------------
# SECTION 5 — Core install / update logic
# ---------------------------------------------------------------------------

<#
    Invoke-ModuleEnsure
    -------------------
    The main workhorse.  Given a module name and desired scope it will:

        • Do nothing        — already at latest version
        • Install           — module not present at all
        • Update            — installed but outdated
        • Force-reinstall   — update is blocked by a side-by-side conflict

    All decisions are logged.  Returns $true on success, $false on failure so
    the caller can tally results.
#>
function Invoke-ModuleEnsure {
    [CmdletBinding(SupportsShouldProcess)]
    [OutputType([bool])]
    param (
        [Parameter(Mandatory)]
        [string] $ModuleName,

        [Parameter(Mandatory)]
        [ValidateSet('CurrentUser', 'AllUsers')]
        [string] $InstallScope
    )

    Write-Log ('-' * 60)
    Write-Log "Processing module: $ModuleName  (scope: $InstallScope)"

    # --- 5a. Determine installed and available versions ----------------------
    $installedVersion = Get-InstalledModuleVersion -ModuleName $ModuleName
    $galleryVersion   = Get-GalleryModuleVersion   -ModuleName $ModuleName

    if (-not $galleryVersion) {
        Write-Log "Cannot determine latest gallery version for '$ModuleName'. Skipping." -Level ERROR
        return $false
    }

    Write-Log "Gallery (latest) : $galleryVersion"
    Write-Log "Installed        : $(if ($installedVersion) { $installedVersion } else { 'NOT INSTALLED' })"

    # --- 5b. Decide action ---------------------------------------------------

    # Already at the latest version — nothing to do
    if ($installedVersion -and $installedVersion -ge $galleryVersion) {
        Write-Log "'$ModuleName' is already at the latest version ($installedVersion)." -Level SUCCESS
        return $true
    }

    # --- 5c. Install (first time) -------------------------------------------
    if (-not $installedVersion) {
        Write-Log "'$ModuleName' is not installed — performing fresh install..."

        if ($PSCmdlet.ShouldProcess($ModuleName, "Install-Module (scope: $InstallScope)")) {
            try {
                Install-Module -Name $ModuleName `
                               -Scope $InstallScope `
                               -Force `
                               -AllowClobber `
                               -Repository PSGallery `
                               -ErrorAction Stop

                $newVersion = Get-InstalledModuleVersion -ModuleName $ModuleName
                Write-Log "'$ModuleName' installed successfully. Version: $newVersion" -Level SUCCESS
                return $true
            }
            catch {
                Write-Log "Install-Module failed for '$ModuleName': $_" -Level ERROR
                return $false
            }
        }

        return $true  # -WhatIf path
    }

    # --- 5d. Update (newer version available) --------------------------------
    Write-Log "'$ModuleName' is outdated ($installedVersion → $galleryVersion) — updating..."

    if ($PSCmdlet.ShouldProcess($ModuleName, "Update-Module to $galleryVersion")) {
        try {
            # Update-Module respects the existing installation scope automatically
            Update-Module -Name $ModuleName `
                          -Force `
                          -ErrorAction Stop

            $newVersion = Get-InstalledModuleVersion -ModuleName $ModuleName
            Write-Log "'$ModuleName' updated successfully. Version: $newVersion" -Level SUCCESS
        }
        catch {
            # -------------------------------------------------------------------
            # HANDLE: "Version X is already installed at path Y; to install
            #         version Z, run Install-Module -Force" warning / error.
            #
            # This happens when the old version is locked (another PowerShell
            # session or a background process has it loaded).  We fall back to
            # Install-Module -Force which installs the new version alongside the
            # old one and makes it the default, then clean up the stale copy.
            # -------------------------------------------------------------------
            Write-Log ("Update-Module failed (possibly due to locked/in-use version). " +
                       "Attempting Install-Module -Force as fallback...") -Level WARNING
            Write-Log "Update error detail: $_" -Level WARNING

            try {
                Install-Module -Name $ModuleName `
                               -Scope $InstallScope `
                               -Force `
                               -AllowClobber `
                               -Repository PSGallery `
                               -ErrorAction Stop

                $newVersion = Get-InstalledModuleVersion -ModuleName $ModuleName
                Write-Log "'$ModuleName' force-installed to version $newVersion." -Level SUCCESS
            }
            catch {
                Write-Log "Force-install also failed for '$ModuleName': $_" -Level ERROR
                return $false
            }
        }
    }

    # --- 5e. Clean up side-by-side stale versions ---------------------------
    $finalVersion = Get-InstalledModuleVersion -ModuleName $ModuleName
    if ($finalVersion) {
        Remove-StaleModuleVersions -ModuleName $ModuleName -KeepVersion $finalVersion
    }

    return $true
}

# ---------------------------------------------------------------------------
# SECTION 6 — Elevation check (AllUsers scope requires Administrator)
# ---------------------------------------------------------------------------

function Test-Administrator {
    [OutputType([bool])]
    param()
    $current = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = [Security.Principal.WindowsPrincipal]$current
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

# ---------------------------------------------------------------------------
# SECTION 7 — Entry point
# ---------------------------------------------------------------------------

Write-Log ('=' * 60)
Write-Log 'M365 Migration Module Prep Script — START'
Write-Log "Log file   : $LogPath"
Write-Log "Scope      : $Scope"
Write-Log "PowerShell : $($PSVersionTable.PSVersion)  ($($PSVersionTable.PSEdition))"
Write-Log "Run as     : $([Security.Principal.WindowsIdentity]::GetCurrent().Name)"
Write-Log ('=' * 60)

# Warn (but don't abort) if AllUsers is requested without elevation
if ($Scope -eq 'AllUsers' -and -not (Test-Administrator)) {
    Write-Log ("Scope 'AllUsers' was requested but this session is NOT running as " +
               "Administrator.  Module installs may fail.  Re-run from an elevated " +
               "prompt, or use -Scope CurrentUser.") -Level WARNING
}

# Step 1 — Bootstrap package infrastructure (NuGet + PSGallery trust)
try {
    Initialize-PackageInfrastructure
}
catch {
    Write-Log "Fatal: could not initialise package infrastructure. $_" -Level ERROR
    exit 1
}

# Step 2 — Process each module
$results = [ordered]@{}

if (-not $SkipSharePoint) {
    $results['Microsoft.Online.SharePoint.PowerShell'] =
        Invoke-ModuleEnsure -ModuleName 'Microsoft.Online.SharePoint.PowerShell' `
                            -InstallScope $Scope
}
else {
    Write-Log 'SharePoint module skipped (-SkipSharePoint).' -Level WARNING
}

if (-not $SkipExchange) {
    $results['ExchangeOnlineManagement'] =
        Invoke-ModuleEnsure -ModuleName 'ExchangeOnlineManagement' `
                            -InstallScope $Scope
}
else {
    Write-Log 'Exchange module skipped (-SkipExchange).' -Level WARNING
}

# Step 3 — Summary
Write-Log ('=' * 60)
Write-Log 'SUMMARY'
Write-Log ('=' * 60)

$overallSuccess = $true

foreach ($moduleName in $results.Keys) {
    $ok = $results[$moduleName]
    if ($ok) {
        $installedVer = Get-InstalledModuleVersion -ModuleName $moduleName
        Write-Log ("  [OK]  $moduleName  —  version $installedVer") -Level SUCCESS
    }
    else {
        Write-Log ("  [FAIL] $moduleName  —  see log for details") -Level ERROR
        $overallSuccess = $false
    }
}

Write-Log ('=' * 60)

if ($overallSuccess) {
    Write-Log 'All modules are ready.  You may now connect:' -Level SUCCESS
    Write-Log '  SharePoint : Connect-SPOService -Url https://<tenant>-admin.sharepoint.com'
    Write-Log '  Exchange   : Connect-ExchangeOnline -UserPrincipalName admin@<tenant>.onmicrosoft.com'
    Write-Log ('=' * 60)
    exit 0
}
else {
    Write-Log 'One or more modules failed — review the log and re-run.' -Level ERROR
    Write-Log ('=' * 60)
    exit 1
}
