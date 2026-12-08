#Requires -RunAsAdministrator

<#
.SYNOPSIS
Installs SQL Server 2025 for a SharePoint Server lab.

.DESCRIPTION
Mounts the supplied SQL Server 2025 ISO and installs a default
Database Engine instance configured for SharePoint Server.

The script:
- Is safe to re-run.
- Does not hard-code passwords.
- Uses dedicated AD service accounts.
- Uses Windows authentication.
- Configures SharePoint-recommended SQL collation.
- Places persistent SQL data/log/backup files on E:.
#>

[CmdletBinding()]
param (
    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]
    $IsoPath = 'C:\Users\ptccl-admin.AD\Downloads\enu_sql_server_2025_enterprise_developer_edition_x64_dvd_116bbb14.iso',

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]
    $SqlServiceAccount = 'AD\sql_svc',

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]
    $SqlAgentAccount = 'AD\sql_agent',

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]
    $SharePointInstallAccount = 'AD\sp_install'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$InstanceName = 'MSSQLSERVER'
$SqlDataPath = 'E:\SQL\Data'
$SqlLogPath = 'E:\SQL\Logs'
$SqlBackupPath = 'E:\SQL\Backup'
$SqlCollation = 'Latin1_General_CI_AS_KS_WS'

function Test-SqlInstanceInstalled {
    [CmdletBinding()]
    param ()

    $Service = Get-Service `
        -Name 'MSSQLSERVER' `
        -ErrorAction SilentlyContinue

    return ($null -ne $Service)
}

function Test-RequiredDirectory {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        [string]
        $Path
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Container)) {
        throw "Required directory does not exist: $Path"
    }
}

if (Test-SqlInstanceInstalled) {
    Write-Information `
        -MessageData 'SQL Server default instance is already installed. SQL installation will be skipped.'

    return
}

if (-not (Test-Path -LiteralPath $IsoPath -PathType Leaf)) {
    throw "SQL Server ISO not found: $IsoPath"
}

foreach ($Path in @(
    $SqlDataPath,
    $SqlLogPath,
    $SqlBackupPath
)) {
    Test-RequiredDirectory -Path $Path
}

Write-Information `
    -MessageData 'Prompting for SQL Server service-account credentials.'

$SqlServiceCredential = Get-Credential `
    -UserName $SqlServiceAccount `
    -Message 'Enter the password for the SQL Server Database Engine service account.'

$SqlAgentCredential = Get-Credential `
    -UserName $SqlAgentAccount `
    -Message 'Enter the password for the SQL Server Agent service account.'

$MountedImage = Get-DiskImage `
    -ImagePath $IsoPath `
    -ErrorAction SilentlyContinue

if (-not $MountedImage.Attached) {
    Write-Information `
        -MessageData "Mounting SQL Server ISO: $IsoPath"

    Mount-DiskImage `
        -ImagePath $IsoPath `
        -StorageType ISO

    $MountedByScript = $true
}
else {
    Write-Information `
        -MessageData 'SQL Server ISO is already mounted.'

    $MountedByScript = $false
}

try {
    $Volume = Get-DiskImage `
        -ImagePath $IsoPath |
        Get-Volume

    if (-not $Volume.DriveLetter) {
        throw 'Unable to determine the drive letter of the mounted SQL ISO.'
    }

    $SetupPath = '{0}:\setup.exe' -f $Volume.DriveLetter

    if (-not (Test-Path -LiteralPath $SetupPath -PathType Leaf)) {
        throw "SQL Server setup.exe not found at $SetupPath"
    }

    Write-Information `
        -MessageData "SQL Server installer located at $SetupPath"

    $SqlServicePassword = $SqlServiceCredential.GetNetworkCredential().Password
    $SqlAgentPassword = $SqlAgentCredential.GetNetworkCredential().Password

    $SetupArguments = @(
        '/ACTION=Install'
        '/Q'
        '/IACCEPTSQLSERVERLICENSETERMS'
        '/FEATURES=SQLENGINE'
        "/INSTANCENAME=$InstanceName"
        "/SQLSVCACCOUNT=`"$SqlServiceAccount`""
        "/SQLSVCPASSWORD=`"$SqlServicePassword`""
        "/AGTSVCACCOUNT=`"$SqlAgentAccount`""
        "/AGTSVCPASSWORD=`"$SqlAgentPassword`""
        '/AGTSVCSTARTUPTYPE=Automatic'
        '/SQLSVCSTARTUPTYPE=Automatic'
        "/SQLCOLLATION=$SqlCollation"
        "/SQLSYSADMINACCOUNTS=`"$SharePointInstallAccount`""
        "/INSTALLSQLDATADIR=`"$SqlDataPath`""
        "/SQLUSERDBDIR=`"$SqlDataPath`""
        "/SQLUSERDBLOGDIR=`"$SqlLogPath`""
        "/SQLBACKUPDIR=`"$SqlBackupPath`""
        '/TCPENABLED=1'
        '/NPENABLED=0'
        '/UpdateEnabled=True'
    )

    Write-Information `
        -MessageData 'Starting unattended SQL Server installation.'

    $Process = Start-Process `
        -FilePath $SetupPath `
        -ArgumentList $SetupArguments `
        -Wait `
        -PassThru

    if ($Process.ExitCode -notin @(0, 3010)) {
        throw "SQL Server Setup failed with exit code $($Process.ExitCode)."
    }

    if ($Process.ExitCode -eq 3010) {
        Write-Warning 'SQL Server Setup completed successfully but requires a restart.'
    }
    else {
        Write-Information `
            -MessageData 'SQL Server Setup completed successfully.'
    }
}
finally {
    if ($MountedByScript) {
        Dismount-DiskImage `
            -ImagePath $IsoPath `
            -ErrorAction SilentlyContinue
    }

    if ($null -ne $SqlServicePassword) {
        $SqlServicePassword = $null
    }

    if ($null -ne $SqlAgentPassword) {
        $SqlAgentPassword = $null
    }
}