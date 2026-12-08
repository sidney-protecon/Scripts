#Requires -RunAsAdministrator

<#
.SYNOPSIS
Applies SharePoint-specific SQL Server post-install configuration.

.DESCRIPTION
Configures:
- MAXDOP = 1
- SharePoint farm login
- SharePoint required SQL roles
- Verifies SQL collation
- Configures reasonable SQL memory limits for a combined SQL/SharePoint lab
#>

[CmdletBinding()]
param (
    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]
    $FarmAccount = 'AD\sp_farm',

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]
    $InstallAccount = 'AD\sp_install'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$ExpectedCollation = 'Latin1_General_CI_AS_KS_WS'

$SqlCmd = Get-Command `
    -Name 'sqlcmd.exe' `
    -ErrorAction SilentlyContinue

if (-not $SqlCmd) {
    throw 'sqlcmd.exe was not found. Install the SQL command-line tools first.'
}

$ConfigurationQuery = @"
SET NOCOUNT ON;

EXEC sys.sp_configure N'show advanced options', 1;
RECONFIGURE;

EXEC sys.sp_configure N'max degree of parallelism', 1;
RECONFIGURE;

EXEC sys.sp_configure N'max server memory (MB)', 16384;
RECONFIGURE;

IF NOT EXISTS (
    SELECT 1
    FROM sys.server_principals
    WHERE name = N'$FarmAccount'
)
BEGIN
    CREATE LOGIN [$FarmAccount] FROM WINDOWS;
END;

ALTER SERVER ROLE [dbcreator]
ADD MEMBER [$FarmAccount];

ALTER SERVER ROLE [securityadmin]
ADD MEMBER [$FarmAccount];

SELECT
    SERVERPROPERTY('ServerName') AS ServerName,
    SERVERPROPERTY('ProductVersion') AS ProductVersion,
    SERVERPROPERTY('Edition') AS Edition,
    SERVERPROPERTY('Collation') AS Collation;

SELECT
    name,
    value_in_use
FROM sys.configurations
WHERE name IN (
    'max degree of parallelism',
    'max server memory (MB)'
);
"@

Write-Information `
    -MessageData 'Applying SharePoint SQL configuration.'

$ConfigurationQuery |
    & $SqlCmd.Source `
        -S 'localhost' `
        -E `
        -b

if ($LASTEXITCODE -ne 0) {
    throw "SQL configuration failed with sqlcmd exit code $LASTEXITCODE."
}

$CollationQuery = @"
SET NOCOUNT ON;
SELECT CONVERT(nvarchar(128), SERVERPROPERTY('Collation'));
"@

$ActualCollation = (
    $CollationQuery |
        & $SqlCmd.Source `
            -S 'localhost' `
            -E `
            -h -1 `
            -W
).Trim()

if ($ActualCollation -ne $ExpectedCollation) {
    Write-Warning "SQL collation is '$ActualCollation'; expected '$ExpectedCollation'."
}
else {
    Write-Information `
        -MessageData "SQL collation verified: $ActualCollation"
}