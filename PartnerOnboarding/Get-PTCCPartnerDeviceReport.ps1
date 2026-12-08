<#
.SYNOPSIS
    Checks a partner's Windows device against a project security policy and writes a
    ProteconCorp, LLC branded HTML report, a JSON report and a SHA-256 hash.

.DESCRIPTION
    Third-party partners run this script on their own Windows device before they are
    given access to a ProteconCorp, LLC project. It is read-only: it changes no settings,
    installs nothing, and makes no network connections. It needs no Protecon credentials.

    The script:
      1. Shows the partner what it collects and asks for consent (nothing is read before
         consent is given).
      2. Reads the per-project policy (Setting/Value CSV or XLSX) or uses the built-in
         defaults.
      3. Checks: Windows version and support status, antivirus and signature age, EDR,
         required security tools, banned applications, BitLocker on the system drive,
         firewall, Secure Boot, TPM, last Windows update, pending restart, local
         administrators and the screen lock.
      4. Writes an HTML report, a JSON report and a ZIP holding both into a new folder,
         plus a .sha256.txt file. The partner uploads the ZIP through the project's
         "Request files" link and sends the ZIP's SHA-256 hash separately (email or
         Teams) so Protecon can confirm the file arrived unchanged.

    Each check returns Pass, Fail, Warning, NotChecked (could not be read, usually
    because the script was not run as administrator) or Info (not required by the
    policy). The overall result is Fail when any check fails, "Pass with warnings" when
    any check is Warning or NotChecked, otherwise Pass.

    Protecon reviewers use -VerifyPackage with the hash the partner sent to confirm the
    ZIP and print its summary.

    Runs in Windows PowerShell 5.1 and PowerShell 7 on Windows 10/11. Running from an
    elevated (Run as administrator) console gives the most complete BitLocker and TPM
    results; without elevation those checks fall back to what a standard user can read.

.PARAMETER PolicyPath
    Per-project policy file: CSV or XLSX with the columns Setting and Value (first
    worksheet for XLSX). Settings not in the file keep their defaults. See the sample
    policy file for every setting.

.PARAMETER OutputPath
    Folder that receives the run folder. Default: the user's Desktop, or Documents when
    there is no Desktop folder.

.PARAMETER PartnerOrganization
    The partner's organization name. Asked for when not given.

.PARAMETER PartnerName
    Name of the person running the check. Asked for when not given.

.PARAMETER PartnerEmail
    Optional contact email of the person running the check.

.PARAMETER AcceptConsent
    Records consent without the interactive prompt (the list of what is collected is
    still shown). Use only when the partner has read the consent statement.

.PARAMETER OpenReport
    Opens the HTML report when the run is finished.

.PARAMETER VerifyPackage
    Protecon reviewer mode: path of a received report ZIP (or JSON). Computes its
    SHA-256, compares it with -ExpectedHash and prints the report summary.

.PARAMETER ExpectedHash
    The SHA-256 hash the partner sent separately. Used with -VerifyPackage.

.PARAMETER Version
    Prints the script version and exits.

.EXAMPLE
    powershell.exe -ExecutionPolicy Bypass -File .\Get-PTCCPartnerDeviceReport.ps1 -PolicyPath .\PartnerDevicePolicy.csv

    Partner run in Windows PowerShell 5.1 with the project policy. Prompts for consent
    and partner details, writes the report to the Desktop.

.EXAMPLE
    pwsh -File .\Get-PTCCPartnerDeviceReport.ps1 -PolicyPath .\PartnerDevicePolicy.xlsx -PartnerOrganization 'Contoso Ltd' -PartnerName 'Alex Doe' -OpenReport

    Partner run in PowerShell 7 with an XLSX policy; opens the HTML report at the end.

.EXAMPLE
    .\Get-PTCCPartnerDeviceReport.ps1 -VerifyPackage "$HOME\Downloads\PTCC-PartnerDeviceReport_PRJ01_LAPTOP1_20261208-140501.zip" -ExpectedHash 3F5A...

    Protecon reviewer: confirms the received ZIP matches the hash the partner sent and
    prints the summary.

.EXAMPLE
    .\Get-PTCCPartnerDeviceReport.ps1 -Version

.NOTES
    Name     : Get-PTCCPartnerDeviceReport.ps1
    Version  : 1.0.1
    Author   : Sidney Robin, ProteconCorp, LLC; assisted by ProteconCorp, LLC's commercially containerized AI
    Contact  : sidney.robin@protecontech.com
    Copyright: (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence  : Proprietary to ProteconCorp, LLC. Not for distribution without written authorization from ProteconCorp, LLC.
               Partners may run this script on their own devices for ProteconCorp, LLC projects.

    Exit codes:
      0  Report written, overall Pass or Pass with warnings (verify: hash matches)
      1  Report written, overall Fail
      2  Input error (policy file, parameters, output folder)
      3  Consent not given
      4  Not running on Windows, or unexpected error
      5  Verify: hash does not match or package unreadable

    Changelog:
      1.0.1 (2026-12-08) TPM check without administrator rights now recognizes TPMs that
            list under a vendor hardware ID (for example STMicroelectronics ACPI\STM0925,
            Infineon, Nuvoton, Pluton): the version comes from the compatible IDs and the
            device name. A TPM found without a readable version is Not checked, not Fail.
            Firmware shown as UEFI when PEFirmwareType is missing but a Secure Boot
            state value exists (seen on Windows 11 26H2).
            A standard-user Fail now says to rerun as administrator if tpm.msc shows a TPM.
      1.0.0 (2026-12-08) First release. Written from requirements only. Consent prompt;
            Setting/Value policy from CSV or XLSX (no Excel needed); checks for Windows
            version and support status (built-in lifecycle table, policy overrides),
            antivirus and signature age, EDR, required security tools, banned
            applications, BitLocker (system drive), firewall, Secure Boot, TPM, last
            Windows update, pending restart, local administrators and screen lock;
            branded HTML, JSON, ZIP and SHA-256 output; -VerifyPackage reviewer mode;
            read-only, no network connections, no credentials.
#>
#Requires -Version 5.1
[CmdletBinding(DefaultParameterSetName = 'Run')]
param(
    [Parameter(ParameterSetName = 'Run')]
    [string]$PolicyPath,

    [Parameter(ParameterSetName = 'Run')]
    [string]$OutputPath,

    [Parameter(ParameterSetName = 'Run')]
    [string]$PartnerOrganization,

    [Parameter(ParameterSetName = 'Run')]
    [string]$PartnerName,

    [Parameter(ParameterSetName = 'Run')]
    [string]$PartnerEmail,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$AcceptConsent,

    [Parameter(ParameterSetName = 'Run')]
    [switch]$OpenReport,

    [Parameter(ParameterSetName = 'Verify', Mandatory = $true)]
    [string]$VerifyPackage,

    [Parameter(ParameterSetName = 'Verify')]
    [string]$ExpectedHash,

    [Parameter(ParameterSetName = 'Version', Mandatory = $true)]
    [switch]$Version
)

Set-StrictMode -Version 2.0

$script:PTCCToolName = 'Get-PTCCPartnerDeviceReport'
$script:PTCCToolVersion = '1.0.1'
$script:PTCCConsentVersion = '1.0'
$script:PTCCBrandRed = '#c63527'
$script:PTCCDefaultContact = 'sidney.robin@protecontech.com'

#region Helpers

function Write-PTCCConsole {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Interactive console tool for partners; output is shown to the person running it, not passed down the pipeline.')]
    [CmdletBinding()]
    param(
        [AllowEmptyString()][string]$Message = '',
        [ConsoleColor]$Color = [ConsoleColor]::Gray
    )
    Write-Host $Message -ForegroundColor $Color
}

function Test-PTCCIsWindows {
    [CmdletBinding()]
    [OutputType([bool])]
    param()
    return ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT)
}

function Resolve-PTCCPath {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$Path)
    return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
}

function Save-PTCCTextFile {
    # Keraunos locked pattern: 50 attempts at 500 ms for a locked file.
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Content
    )
    $encoding = New-Object System.Text.UTF8Encoding($false)
    for ($attempt = 1; $attempt -le 50; $attempt++) {
        try {
            [IO.File]::WriteAllText($Path, $Content, $encoding)
            return
        }
        catch [IO.IOException] {
            if ($attempt -eq 50) { throw }
            Start-Sleep -Milliseconds 500
        }
    }
}

function Get-PTCCSha256 {
    [CmdletBinding()]
    [OutputType([string])]
    param([Parameter(Mandatory = $true)][string]$Path)
    return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToUpperInvariant()
}

function ConvertTo-PTCCBool {
    [CmdletBinding()]
    [OutputType([bool])]
    param([AllowNull()][object]$Value, [string]$SettingName)
    $text = ([string]$Value).Trim().ToLowerInvariant()
    if (@('true', 'yes', 'y', '1', 'on') -contains $text) { return $true }
    if (@('false', 'no', 'n', '0', 'off') -contains $text) { return $false }
    throw "Setting '$SettingName' must be true or false (found '$Value')."
}

function ConvertTo-PTCCNumber {
    [CmdletBinding()]
    [OutputType([double])]
    param([AllowNull()][object]$Value, [string]$SettingName)
    $number = 0.0
    $ok = [double]::TryParse(([string]$Value).Trim(), [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$number)
    if (-not $ok -or $number -lt 0) { throw "Setting '$SettingName' must be a number of 0 or more (found '$Value')." }
    return $number
}

function Split-PTCCList {
    [CmdletBinding()]
    [OutputType([object[]])]
    param([AllowNull()][AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return ,([string[]]@()) }
    $items = @($Text -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
    return ,([string[]]$items)
}

function Test-PTCCNameMatch {
    # Case-insensitive match; a pattern without wildcards matches anywhere in the name.
    [CmdletBinding()]
    [OutputType([bool])]
    param([string]$Name, [string]$Pattern)
    if ([string]::IsNullOrWhiteSpace($Name) -or [string]::IsNullOrWhiteSpace($Pattern)) { return $false }
    $p = $Pattern.Trim()
    if ($p -notmatch '[\*\?\[]') { $p = "*$p*" }
    return ($Name -like $p)
}

function Get-PTCCRegistryValue {
    # Reads the 64-bit registry view even from a 32-bit PowerShell host.
    [CmdletBinding()]
    param(
        [ValidateSet('LocalMachine', 'CurrentUser')][string]$Hive = 'LocalMachine',
        [Parameter(Mandatory = $true)][string]$Key,
        [Parameter(Mandatory = $true)][string]$Name
    )
    $view = [Microsoft.Win32.RegistryView]::Default
    if ([Environment]::Is64BitOperatingSystem) { $view = [Microsoft.Win32.RegistryView]::Registry64 }
    $base = $null
    $sub = $null
    try {
        $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::$Hive, $view)
        $sub = $base.OpenSubKey($Key)
        if ($null -eq $sub) { return $null }
        return $sub.GetValue($Name, $null)
    }
    catch { return $null }
    finally {
        if ($null -ne $sub) { $sub.Dispose() }
        if ($null -ne $base) { $base.Dispose() }
    }
}

function Test-PTCCRegistryKey {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [ValidateSet('LocalMachine', 'CurrentUser')][string]$Hive = 'LocalMachine',
        [Parameter(Mandatory = $true)][string]$Key
    )
    $view = [Microsoft.Win32.RegistryView]::Default
    if ([Environment]::Is64BitOperatingSystem) { $view = [Microsoft.Win32.RegistryView]::Registry64 }
    $base = $null
    $sub = $null
    try {
        $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::$Hive, $view)
        $sub = $base.OpenSubKey($Key)
        return ($null -ne $sub)
    }
    catch { return $false }
    finally {
        if ($null -ne $sub) { $sub.Dispose() }
        if ($null -ne $base) { $base.Dispose() }
    }
}

function ConvertFrom-PTCCSecurityCenterState {
    # Windows Security Center productState: middle byte 0x10/0x11 = enabled, last byte 0x00 = up to date.
    [CmdletBinding()]
    param([AllowNull()][object]$ProductState)
    if ($null -eq $ProductState) { return [pscustomobject]@{ Enabled = $null; UpToDate = $null } }
    $hex = '{0:x6}' -f [int64]$ProductState
    $hex = $hex.Substring($hex.Length - 6)
    $mid = $hex.Substring(2, 2)
    $last = $hex.Substring(4, 2)
    return [pscustomobject]@{
        Enabled  = (@('10', '11') -contains $mid)
        UpToDate = ($last -eq '00')
    }
}

#endregion Helpers

#region Policy

function Get-PTCCDefaultPolicy {
    [CmdletBinding()]
    [OutputType([System.Collections.Specialized.OrderedDictionary])]
    param()
    $policy = [ordered]@{
        ProjectName             = ''
        ProjectCode             = ''
        ContactEmail            = $script:PTCCDefaultContact
        RequestFilesUrl         = ''
        LogoFile                = ''
        MinimumOSBuild          = 22000
        RequireSupportedRelease = $true
        AllowWindows10ESU       = $false
        RequireAntivirus        = $true
        MaxSignatureAgeDays     = 3
        RequireEDR              = $false
        RequiredSecurityTools   = ''
        BannedApplications      = ''
        RequireBitLocker        = $true
        RequireFirewall         = $true
        RequireSecureBoot       = $true
        RequireTPM              = $true
        MinimumTPMVersion       = 2.0
        MaxDaysSinceLastUpdate  = 35
        FailOnPendingReboot     = $false
        AllowUserLocalAdmin     = $true
        MaxLocalAdministrators  = 0
        MaxScreenLockMinutes    = 15
        TreatNotCheckedAsFail   = $false
    }
    $policy['LifecycleOverrides'] = @{}
    return $policy
}

function Read-PTCCXlsxSettingRow {
    # Minimal XLSX reader (no Excel or modules): first worksheet, columns A and B.
    [CmdletBinding()]
    [OutputType([object[]])]
    param([Parameter(Mandatory = $true)][string]$Path)
    Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $readEntry = {
            param($EntryName)
            $entry = $zip.GetEntry($EntryName)
            if ($null -eq $entry) { return $null }
            $reader = New-Object IO.StreamReader($entry.Open())
            try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
            $doc = New-Object Xml.XmlDocument
            $doc.XmlResolver = $null
            $doc.LoadXml($text)
            return $doc
        }

        $sheetPath = 'xl/worksheets/sheet1.xml'
        $workbook = & $readEntry 'xl/workbook.xml'
        $rels = & $readEntry 'xl/_rels/workbook.xml.rels'
        if ($null -ne $workbook -and $null -ne $rels) {
            $firstSheet = $workbook.SelectSingleNode("//*[local-name()='sheets']/*[local-name()='sheet']")
            if ($null -ne $firstSheet) {
                $relId = $null
                foreach ($attr in $firstSheet.Attributes) { if ($attr.LocalName -eq 'id') { $relId = $attr.Value } }
                foreach ($rel in $rels.SelectNodes("//*[local-name()='Relationship']")) {
                    if ($rel.GetAttribute('Id') -eq $relId) {
                        $target = $rel.GetAttribute('Target')
                        if ($target.StartsWith('/')) { $sheetPath = $target.TrimStart('/') } else { $sheetPath = 'xl/' + $target }
                    }
                }
            }
        }

        $shared = New-Object System.Collections.Generic.List[string]
        $sst = & $readEntry 'xl/sharedStrings.xml'
        if ($null -ne $sst) {
            foreach ($si in $sst.SelectNodes("//*[local-name()='si']")) {
                $sb = New-Object Text.StringBuilder
                foreach ($t in $si.SelectNodes(".//*[local-name()='t']")) { [void]$sb.Append($t.InnerText) }
                $shared.Add($sb.ToString())
            }
        }

        $sheet = & $readEntry $sheetPath
        if ($null -eq $sheet) { throw "The workbook has no readable first worksheet ($sheetPath)." }
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($row in $sheet.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']")) {
            $cells = @{ A = ''; B = '' }
            foreach ($c in $row.SelectNodes("*[local-name()='c']")) {
                $ref = $c.GetAttribute('r')
                $col = ($ref -replace '\d', '').ToUpperInvariant()
                if ($col -ne 'A' -and $col -ne 'B') { continue }
                $type = $c.GetAttribute('t')
                $value = ''
                if ($type -eq 'inlineStr') {
                    $sb = New-Object Text.StringBuilder
                    foreach ($t in $c.SelectNodes(".//*[local-name()='t']")) { [void]$sb.Append($t.InnerText) }
                    $value = $sb.ToString()
                }
                else {
                    $v = $c.SelectSingleNode("*[local-name()='v']")
                    if ($null -ne $v) {
                        $value = $v.InnerText
                        if ($type -eq 's') { $value = $shared[[int]$value] }
                        elseif ($type -eq 'b') { if ($value -eq '1') { $value = 'true' } else { $value = 'false' } }
                    }
                }
                $cells[$col] = $value
            }
            $rows.Add([pscustomobject]@{ Setting = $cells['A']; Value = $cells['B'] })
        }

        $result = New-Object System.Collections.Generic.List[object]
        $headerFound = $false
        foreach ($r in $rows) {
            if (-not $headerFound) {
                if (([string]$r.Setting).Trim() -eq 'Setting' -and ([string]$r.Value).Trim() -eq 'Value') { $headerFound = $true }
                continue
            }
            $result.Add($r)
        }
        if (-not $headerFound) { throw "The first worksheet needs a header row with 'Setting' in column A and 'Value' in column B." }
        return , $result.ToArray()
    }
    finally {
        $zip.Dispose()
    }
}

function Import-PTCCPolicy {
    [CmdletBinding()]
    param([AllowEmptyString()][string]$Path)

    $policy = Get-PTCCDefaultPolicy
    $info = [ordered]@{ Source = 'Built-in defaults'; FileName = ''; FileHash = ''; Folder = ''; Warnings = (New-Object System.Collections.Generic.List[string]) }
    if ([string]::IsNullOrWhiteSpace($Path)) {
        return [pscustomobject]@{ Policy = $policy; Info = $info }
    }

    $full = Resolve-PTCCPath -Path $Path
    if (-not (Test-Path -LiteralPath $full -PathType Leaf)) { throw "Policy file not found: $full" }
    $ext = [IO.Path]::GetExtension($full).ToLowerInvariant()
    $rows = @()
    if ($ext -eq '.csv') {
        $csv = @(Import-Csv -LiteralPath $full)
        if ($csv.Count -gt 0) {
            $names = @($csv[0].PSObject.Properties.Name)
            if (-not ($names -contains 'Setting' -and $names -contains 'Value')) { throw "The policy CSV needs the columns Setting and Value (found: $($names -join ', '))." }
        }
        $rows = $csv
    }
    elseif ($ext -eq '.xlsx') {
        $rows = Read-PTCCXlsxSettingRow -Path $full
    }
    else {
        throw "Policy file must be .csv or .xlsx (found '$ext')."
    }

    $info.Source = 'Policy file'
    $info.FileName = [IO.Path]::GetFileName($full)
    $info.FileHash = Get-PTCCSha256 -Path $full
    $info.Folder = [IO.Path]::GetDirectoryName($full)

    $boolNames = @('RequireSupportedRelease', 'AllowWindows10ESU', 'RequireAntivirus', 'RequireEDR', 'RequireBitLocker', 'RequireFirewall', 'RequireSecureBoot', 'RequireTPM', 'FailOnPendingReboot', 'AllowUserLocalAdmin', 'TreatNotCheckedAsFail')
    $numberNames = @('MinimumOSBuild', 'MaxSignatureAgeDays', 'MinimumTPMVersion', 'MaxDaysSinceLastUpdate', 'MaxLocalAdministrators', 'MaxScreenLockMinutes')
    $seen = @{}
    foreach ($row in $rows) {
        $name = ([string]$row.Setting).Trim()
        $value = ([string]$row.Value).Trim()
        if ($name -eq '' -or $name.StartsWith('#')) { continue }
        if ($seen.ContainsKey($name)) { $info.Warnings.Add("Setting '$name' appears more than once; the last value is used.") }
        $seen[$name] = $true

        if ($name -like 'Lifecycle.*') {
            $release = $name.Substring(10).Trim().ToUpperInvariant()
            if ($release -notmatch '^\d{2}H\d$') { throw "Setting '$name': release must look like 25H2." }
            $entry = @{ Release = $release; HomePro = $null; Enterprise = $null }
            foreach ($part in ($value -split ';')) {
                $kv = $part -split '=', 2
                if ($kv.Count -ne 2) { continue }
                $key = $kv[0].Trim()
                $dateText = $kv[1].Trim()
                $date = [datetime]::MinValue
                if (-not [datetime]::TryParseExact($dateText, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$date)) {
                    throw "Setting '$name': date '$dateText' must be yyyy-MM-dd."
                }
                if ($key -eq 'HomePro') { $entry.HomePro = $date }
                elseif ($key -eq 'Enterprise') { $entry.Enterprise = $date }
                else { throw "Setting '$name': use HomePro=yyyy-MM-dd;Enterprise=yyyy-MM-dd." }
            }
            if ($null -eq $entry.HomePro -or $null -eq $entry.Enterprise) { throw "Setting '$name' needs both HomePro and Enterprise dates." }
            $policy.LifecycleOverrides[$release] = $entry
            continue
        }

        if (-not $policy.Contains($name) -or $name -eq 'LifecycleOverrides') {
            $info.Warnings.Add("Unknown setting '$name' ignored.")
            continue
        }
        if ($boolNames -contains $name) { $policy[$name] = ConvertTo-PTCCBool -Value $value -SettingName $name }
        elseif ($numberNames -contains $name) { $policy[$name] = ConvertTo-PTCCNumber -Value $value -SettingName $name }
        else { $policy[$name] = $value }
    }

    if ($info.Warnings.Count -gt 0) {
        foreach ($w in $info.Warnings) { Write-Warning $w }
    }
    return [pscustomobject]@{ Policy = $policy; Info = $info }
}

#endregion Policy

#region Windows lifecycle

function Get-PTCCLifecycleTable {
    # End of servicing dates (last day of updates). Sources: Microsoft Learn Windows 11 /
    # Windows 10 release information and lifecycle pages. Policy rows Lifecycle.<release>
    # override or extend this table.
    [CmdletBinding()]
    [OutputType([object[]])]
    param()
    $d = { param($s) [datetime]::ParseExact($s, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) }
    return @(
        @{ Release = '21H2'; HomePro = (& $d '2023-10-10'); Enterprise = (& $d '2024-10-08') },
        @{ Release = '22H2'; HomePro = (& $d '2024-10-08'); Enterprise = (& $d '2025-10-14') },
        @{ Release = '23H2'; HomePro = (& $d '2025-11-11'); Enterprise = (& $d '2026-11-10') },
        @{ Release = '24H2'; HomePro = (& $d '2026-10-13'); Enterprise = (& $d '2027-10-12') },
        @{ Release = '25H2'; HomePro = (& $d '2027-10-12'); Enterprise = (& $d '2028-10-10') },
        @{ Release = '26H1'; HomePro = (& $d '2028-03-14'); Enterprise = (& $d '2028-03-14') }
    )
}

function Get-PTCCLtscEndDate {
    [CmdletBinding()]
    param([int]$Build, [string]$EditionId)
    $d = { param($s) [datetime]::ParseExact($s, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) }
    $iot = ($EditionId -like 'IoT*')
    if ($Build -eq 26100) { if ($iot) { return (& $d '2034-10-10') } else { return (& $d '2029-10-09') } }
    if ($Build -eq 19044) { if ($iot) { return (& $d '2032-01-13') } else { return (& $d '2027-01-12') } }
    return $null
}

function ConvertTo-PTCCReleaseRank {
    [CmdletBinding()]
    [OutputType([int])]
    param([string]$Release)
    if ($Release -match '^(\d{2})H(\d)$') { return ([int]$Matches[1] * 10 + [int]$Matches[2]) }
    return -1
}

#endregion Windows lifecycle

#region Data collection (Windows, read-only)

function Get-PTCCOsFact {
    [CmdletBinding()]
    param()
    $key = 'SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    $caption = $null
    $arch = $null
    try {
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop
        $caption = $os.Caption
        $arch = $os.OSArchitecture
    }
    catch { $caption = $null }
    $buildText = [string](Get-PTCCRegistryValue -Key $key -Name 'CurrentBuild')
    $build = 0
    [void][int]::TryParse($buildText, [ref]$build)
    $ubr = Get-PTCCRegistryValue -Key $key -Name 'UBR'
    return [pscustomobject]@{
        Caption          = $caption
        Architecture     = $arch
        Build            = $build
        Ubr              = $ubr
        DisplayVersion   = [string](Get-PTCCRegistryValue -Key $key -Name 'DisplayVersion')
        EditionId        = [string](Get-PTCCRegistryValue -Key $key -Name 'EditionID')
        InstallationType = [string](Get-PTCCRegistryValue -Key $key -Name 'InstallationType')
    }
}

function Get-PTCCDefenderFact {
    [CmdletBinding()]
    param()
    try {
        $s = Get-CimInstance -Namespace 'root/Microsoft/Windows/Defender' -ClassName MSFT_MpComputerStatus -ErrorAction Stop
        $lastUpdated = $null
        if ($null -ne $s.AntivirusSignatureLastUpdated) { $lastUpdated = [datetime]$s.AntivirusSignatureLastUpdated }
        $tamper = $null
        if ($s.PSObject.Properties.Name -contains 'IsTamperProtected') { $tamper = $s.IsTamperProtected }
        $mode = $null
        if ($s.PSObject.Properties.Name -contains 'AMRunningMode') { $mode = [string]$s.AMRunningMode }
        return [pscustomobject]@{
            Available                 = $true
            AntivirusEnabled          = [bool]$s.AntivirusEnabled
            RealTimeProtectionEnabled = [bool]$s.RealTimeProtectionEnabled
            RunningMode               = $mode
            SignatureLastUpdated      = $lastUpdated
            SignatureVersion          = [string]$s.AntivirusSignatureVersion
            TamperProtected           = $tamper
        }
    }
    catch {
        return [pscustomobject]@{ Available = $false; AntivirusEnabled = $false; RealTimeProtectionEnabled = $false; RunningMode = $null; SignatureLastUpdated = $null; SignatureVersion = $null; TamperProtected = $null }
    }
}

function Get-PTCCSecurityCenterProduct {
    [CmdletBinding()]
    param([ValidateSet('AntiVirusProduct', 'FirewallProduct', 'AntiSpywareProduct')][string]$ClassName)
    $list = New-Object System.Collections.Generic.List[object]
    try {
        foreach ($p in @(Get-CimInstance -Namespace 'root/SecurityCenter2' -ClassName $ClassName -ErrorAction Stop)) {
            $state = ConvertFrom-PTCCSecurityCenterState -ProductState $p.productState
            $list.Add([pscustomobject]@{ Name = [string]$p.displayName; Enabled = $state.Enabled; UpToDate = $state.UpToDate })
        }
        return [pscustomobject]@{ Available = $true; Products = $list.ToArray() }
    }
    catch {
        return [pscustomobject]@{ Available = $false; Products = @() }
    }
}

function Get-PTCCEdrFact {
    [CmdletBinding()]
    param()
    $known = @(
        @{ Vendor = 'Microsoft Defender for Endpoint'; Pattern = 'Sense' ; Field = 'Name' },
        @{ Vendor = 'CrowdStrike Falcon'; Pattern = 'CrowdStrike Falcon*'; Field = 'DisplayName' },
        @{ Vendor = 'SentinelOne'; Pattern = 'Sentinel Agent*'; Field = 'DisplayName' },
        @{ Vendor = 'SentinelOne'; Pattern = 'SentinelOne*'; Field = 'DisplayName' },
        @{ Vendor = 'Carbon Black'; Pattern = 'Carbon Black*'; Field = 'DisplayName' },
        @{ Vendor = 'Cortex XDR'; Pattern = 'Cortex XDR*'; Field = 'DisplayName' },
        @{ Vendor = 'Sophos Endpoint'; Pattern = 'Sophos Endpoint Defense*'; Field = 'DisplayName' },
        @{ Vendor = 'Trellix / FireEye'; Pattern = 'xagt'; Field = 'Name' },
        @{ Vendor = 'Cybereason'; Pattern = 'Cybereason*'; Field = 'DisplayName' },
        @{ Vendor = 'Elastic'; Pattern = 'Elastic Endpoint*'; Field = 'DisplayName' },
        @{ Vendor = 'Huntress'; Pattern = 'Huntress*'; Field = 'DisplayName' },
        @{ Vendor = 'Bitdefender'; Pattern = 'EPSecurityService'; Field = 'Name' },
        @{ Vendor = 'ESET'; Pattern = 'ESET Inspect*'; Field = 'DisplayName' }
    )
    $services = @()
    $servicesRead = $true
    try { $services = @(Get-CimInstance -ClassName Win32_Service -ErrorAction Stop | Select-Object Name, DisplayName, State) }
    catch { $servicesRead = $false }

    $found = New-Object System.Collections.Generic.List[string]
    foreach ($k in $known) {
        foreach ($svc in $services) {
            if ([string]$svc.State -ne 'Running') { continue }
            if ([string]$svc.($k.Field) -like $k.Pattern) {
                if ($k.Vendor -eq 'Microsoft Defender for Endpoint') {
                    $onboard = Get-PTCCRegistryValue -Key 'SOFTWARE\Microsoft\Windows Advanced Threat Protection\Status' -Name 'OnboardingState'
                    if ([string]$onboard -ne '1') { continue }
                }
                if (-not $found.Contains($k.Vendor)) { $found.Add($k.Vendor) }
            }
        }
    }
    $serviceNames = New-Object System.Collections.Generic.List[string]
    foreach ($svc in $services) { $serviceNames.Add([string]$svc.DisplayName) }
    return [pscustomobject]@{ ServicesRead = $servicesRead; Found = $found.ToArray(); ServiceDisplayNames = $serviceNames.ToArray() }
}

function Get-PTCCInstalledAppName {
    # Display names only; used for matching and never written to the report in full.
    [CmdletBinding()]
    param()
    $names = New-Object System.Collections.Generic.HashSet[string]([StringComparer]::OrdinalIgnoreCase)
    $roots = @(
        @{ Hive = [Microsoft.Win32.RegistryHive]::LocalMachine; View = [Microsoft.Win32.RegistryView]::Registry64; Key = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall' },
        @{ Hive = [Microsoft.Win32.RegistryHive]::LocalMachine; View = [Microsoft.Win32.RegistryView]::Registry32; Key = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall' },
        @{ Hive = [Microsoft.Win32.RegistryHive]::CurrentUser; View = [Microsoft.Win32.RegistryView]::Default; Key = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall' }
    )
    $ok = $false
    foreach ($r in $roots) {
        $base = $null
        $key = $null
        try {
            $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey($r.Hive, $r.View)
            $key = $base.OpenSubKey($r.Key)
            if ($null -eq $key) { continue }
            $ok = $true
            foreach ($subName in $key.GetSubKeyNames()) {
                $sub = $key.OpenSubKey($subName)
                if ($null -eq $sub) { continue }
                try {
                    $dn = [string]$sub.GetValue('DisplayName', '')
                    if ($dn.Trim() -ne '') { [void]$names.Add($dn.Trim()) }
                }
                finally { $sub.Dispose() }
            }
        }
        catch { Write-Verbose "Uninstall key not readable: $($r.Key)" }
        finally {
            if ($null -ne $key) { $key.Dispose() }
            if ($null -ne $base) { $base.Dispose() }
        }
    }
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($n in $names) { $list.Add($n) }
    return [pscustomobject]@{ Read = $ok; Names = $list.ToArray() }
}

function Get-PTCCBitLockerFact {
    [CmdletBinding()]
    param()
    $drive = $env:SystemDrive
    if ([string]::IsNullOrWhiteSpace($drive)) { $drive = 'C:' }
    try {
        $vol = Get-CimInstance -Namespace 'root/CIMV2/Security/MicrosoftVolumeEncryption' -ClassName Win32_EncryptableVolume -Filter "DriveLetter='$drive'" -ErrorAction Stop
        if ($null -ne $vol) {
            $status = 'Unknown'
            if ($vol.ProtectionStatus -eq 1) { $status = 'On' } elseif ($vol.ProtectionStatus -eq 0) { $status = 'Off' }
            $conversion = $null
            if ($vol.PSObject.Properties.Name -contains 'ConversionStatus') { $conversion = $vol.ConversionStatus }
            if ($status -eq 'Off' -and $conversion -eq 1) { $status = 'Suspended' }
            if ($conversion -eq 2) { $status = 'Encrypting' }
            if ($conversion -eq 3) { $status = 'Decrypting' }
            return [pscustomobject]@{ Drive = $drive; Status = $status; Method = 'Administrator (BitLocker WMI)'; EncryptionMethod = $vol.EncryptionMethod }
        }
    }
    catch { Write-Verbose 'BitLocker WMI not readable (needs administrator); using the Shell property.' }
    try {
        $shell = New-Object -ComObject Shell.Application
        $value = $shell.NameSpace("$drive\").Self.ExtendedProperty('System.Volume.BitLockerProtection')
        $map = @{ 1 = 'On'; 2 = 'Off'; 3 = 'Encrypting'; 4 = 'Decrypting'; 5 = 'Suspended'; 6 = 'On'; 8 = 'Off' }
        $status = 'Unknown'
        if ($null -ne $value -and $map.ContainsKey([int]$value)) { $status = $map[[int]$value] }
        return [pscustomobject]@{ Drive = $drive; Status = $status; Method = 'Standard user (Windows Shell)'; EncryptionMethod = $null }
    }
    catch {
        return [pscustomobject]@{ Drive = $drive; Status = 'Unknown'; Method = 'Not readable'; EncryptionMethod = $null }
    }
}

function Get-PTCCFirewallFact {
    [CmdletBinding()]
    param()
    $profiles = New-Object System.Collections.Generic.List[object]
    $method = 'NetSecurity (active policy)'
    try {
        foreach ($p in @(Get-NetFirewallProfile -PolicyStore ActiveStore -ErrorAction Stop)) {
            $profiles.Add([pscustomobject]@{ Name = [string]$p.Name; Enabled = ([string]$p.Enabled -eq 'True') })
        }
    }
    catch {
        $method = 'Registry'
        foreach ($pair in @(@('Domain', 'DomainProfile'), @('Private', 'StandardProfile'), @('Public', 'PublicProfile'))) {
            $gpo = Get-PTCCRegistryValue -Key "SOFTWARE\Policies\Microsoft\WindowsFirewall\$($pair[1])" -Name 'EnableFirewall'
            $local = Get-PTCCRegistryValue -Key "SYSTEM\CurrentControlSet\Services\SharedAccess\Parameters\FirewallPolicy\$($pair[1])" -Name 'EnableFirewall'
            $value = $local
            if ($null -ne $gpo) { $value = $gpo }
            $enabled = $null
            if ($null -ne $value) { $enabled = ([int]$value -eq 1) }
            $profiles.Add([pscustomobject]@{ Name = $pair[0]; Enabled = $enabled })
        }
    }
    return [pscustomobject]@{ Method = $method; Profiles = $profiles.ToArray(); ThirdParty = (Get-PTCCSecurityCenterProduct -ClassName FirewallProduct) }
}

function ConvertFrom-PTCCTpmDevice {
    <#
    .SYNOPSIS
        Finds the TPM in a list of security devices (standard-user fallback).
    .DESCRIPTION
        TPM chips list under their own vendor hardware ID (for example ACPI\STM0925,
        ACPI\IFX0785, ACPI\NTC0702, ACPI\MSFT0200 for Pluton), so the version is read from
        the compatible IDs (ACPI\MSFT0101 = TPM 2.0, ACPI\PNP0C31 = TPM 1.2) and from the
        device name ("Trusted Platform Module 2.0"). The highest version found wins.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param([object[]]$Device = @())
    $present = $false
    $version = $null
    $ready = $null
    $best = -1.0
    foreach ($dev in @($Device)) {
        if ($null -eq $dev) { continue }
        $ids = @([string]$dev.DeviceID) + @($dev.CompatibleID | ForEach-Object { [string]$_ }) + @($dev.HardwareID | ForEach-Object { [string]$_ })
        $name = [string]$dev.Name
        $devVersion = $null
        $isTpm = $false
        if (@($ids | Where-Object { $_ -like 'ACPI\MSFT0101*' }).Count -gt 0) { $isTpm = $true; $devVersion = '2.0' }
        if ($name -match 'Trusted Platform Module\s+(\d+\.\d+)') { $isTpm = $true; if ($null -eq $devVersion) { $devVersion = $Matches[1] } }
        elseif ($name -match 'Trusted Platform Module|\bTPM\b') { $isTpm = $true }
        if (@($ids | Where-Object { $_ -like 'ACPI\PNP0C31*' }).Count -gt 0) { $isTpm = $true; if ($null -eq $devVersion) { $devVersion = '1.2' } }
        if (-not $isTpm) { continue }
        $num = -0.5
        if ($null -ne $devVersion) { $num = [double]::Parse($devVersion, [Globalization.CultureInfo]::InvariantCulture) }
        if ($num -gt $best) {
            $best = $num
            $present = $true
            $version = $devVersion
            $ready = ([string]$dev.Status -eq 'OK')
        }
    }
    return [pscustomobject]@{ Present = $present; Version = $version; Ready = $ready }
}

function Get-PTCCSecureBootTpmFact {
    [CmdletBinding()]
    param()
    $firmware = Get-PTCCRegistryValue -Key 'SYSTEM\CurrentControlSet\Control' -Name 'PEFirmwareType'
    $firmwareText = 'Unknown'
    if ([string]$firmware -eq '2') { $firmwareText = 'UEFI' } elseif ([string]$firmware -eq '1') { $firmwareText = 'Legacy BIOS' }
    $sb = Get-PTCCRegistryValue -Key 'SYSTEM\CurrentControlSet\Control\SecureBoot\State' -Name 'UEFISecureBootEnabled'
    $secureBoot = $null
    if ($null -ne $sb) { $secureBoot = ([int]$sb -eq 1) }
    # PEFirmwareType is missing on some builds; a Secure Boot state value exists only on UEFI firmware.
    if ($firmwareText -eq 'Unknown' -and $null -ne $sb) { $firmwareText = 'UEFI' }
    elseif ($firmwareText -eq 'Legacy BIOS') { $secureBoot = $false }

    $tpmPresent = $null
    $tpmVersion = $null
    $tpmReady = $null
    $tpmMethod = 'Not readable'
    try {
        $tpm = Get-CimInstance -Namespace 'root/CIMV2/Security/MicrosoftTpm' -ClassName Win32_Tpm -ErrorAction Stop
        if ($null -ne $tpm) {
            $tpmPresent = $true
            $tpmVersion = (([string]$tpm.SpecVersion) -split ',')[0].Trim()
            $tpmReady = ([bool]$tpm.IsEnabled_InitialValue -and [bool]$tpm.IsActivated_InitialValue)
            $tpmMethod = 'Administrator (TPM WMI)'
        }
        else {
            $tpmPresent = $false
            $tpmMethod = 'Administrator (TPM WMI)'
        }
    }
    catch {
        try {
            $devices = @(Get-CimInstance -ClassName Win32_PnPEntity -Filter "PNPClass='SecurityDevices'" -ErrorAction Stop)
            $tpmMethod = 'Standard user (device list)'
            $found = ConvertFrom-PTCCTpmDevice -Device $devices
            $tpmPresent = $found.Present
            $tpmVersion = $found.Version
            $tpmReady = $found.Ready
        }
        catch { $tpmMethod = 'Not readable' }
    }
    return [pscustomobject]@{
        Firmware   = $firmwareText
        SecureBoot = $secureBoot
        TpmPresent = $tpmPresent
        TpmVersion = $tpmVersion
        TpmReady   = $tpmReady
        TpmMethod  = $tpmMethod
    }
}

function Get-PTCCUpdateFact {
    [CmdletBinding()]
    param()
    $lastQuality = $null
    $lastAny = $null
    $source = 'Not readable'
    try {
        $session = New-Object -ComObject Microsoft.Update.Session
        $searcher = $session.CreateUpdateSearcher()
        $total = $searcher.GetTotalHistoryCount()
        if ($total -gt 0) {
            $history = $searcher.QueryHistory(0, [Math]::Min($total, 500))
            foreach ($h in $history) {
                if ($h.Operation -ne 1) { continue }
                if (@(2, 3) -notcontains [int]$h.ResultCode) { continue }
                $title = [string]$h.Title
                if ($title -match 'KB2267602|KB2461484|KB4052623|KB915597|Security Intelligence|Definition Update') { continue }
                $date = ([datetime]$h.Date).ToLocalTime()
                if ($null -eq $lastAny -or $date -gt $lastAny) { $lastAny = $date }
                if ($title -match 'Cumulative Update' -and $title -notmatch '\.NET') {
                    if ($null -eq $lastQuality -or $date -gt $lastQuality) { $lastQuality = $date }
                }
            }
        }
        $source = 'Windows Update history'
    }
    catch { Write-Verbose 'Windows Update history not readable; using installed hotfix list.' }
    if ($null -eq $lastQuality) {
        try {
            foreach ($q in @(Get-CimInstance -ClassName Win32_QuickFixEngineering -ErrorAction Stop)) {
                if ($null -eq $q.InstalledOn -or [string]$q.InstalledOn -eq '') { continue }
                $d = [datetime]::MinValue
                if ($q.InstalledOn -is [datetime]) { $d = [datetime]$q.InstalledOn }
                elseif (-not [datetime]::TryParse([string]$q.InstalledOn, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$d)) { continue }
                if ([string]$q.Description -match 'Security Update|Update') {
                    if ($null -eq $lastQuality -or $d -gt $lastQuality) { $lastQuality = $d }
                }
            }
            if ($source -eq 'Not readable') { $source = 'Installed hotfix list' } else { $source = "$source + installed hotfix list" }
        }
        catch { Write-Verbose 'Installed hotfix list not readable.' }
    }
    return [pscustomobject]@{ LastQualityUpdate = $lastQuality; LastAnyUpdate = $lastAny; Source = $source }
}

function Get-PTCCPendingRebootFact {
    [CmdletBinding()]
    param()
    $reasons = New-Object System.Collections.Generic.List[string]
    if (Test-PTCCRegistryKey -Key 'SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') { $reasons.Add('Windows component servicing') }
    if (Test-PTCCRegistryKey -Key 'SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired') { $reasons.Add('Windows Update') }
    return [pscustomobject]@{ Pending = ($reasons.Count -gt 0); Reasons = $reasons.ToArray() }
}

function Get-PTCCLocalAdminFact {
    [CmdletBinding()]
    param()
    $adminSid = New-Object Security.Principal.SecurityIdentifier('S-1-5-32-544')
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    $isElevated = $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    $userIsMember = $false
    foreach ($g in $identity.Groups) { if ($g.Value -eq $adminSid.Value) { $userIsMember = $true } }
    $result = [ordered]@{ Read = $false; TotalMembers = $null; CountedMembers = $null; BuiltInAdministratorEnabled = $null; CurrentUserIsAdmin = $userIsMember; Elevated = $isElevated }
    try {
        $groupName = $adminSid.Translate([Security.Principal.NTAccount]).Value.Split('\')[-1]
        $group = [ADSI]("WinNT://$env:COMPUTERNAME/$groupName,group")
        $members = @($group.Invoke('Members'))
        $total = 0
        $counted = 0
        $builtInEnabled = $null
        foreach ($m in $members) {
            $total++
            $sidBytes = $m.GetType().InvokeMember('objectSid', 'GetProperty', $null, $m, $null)
            $sid = New-Object Security.Principal.SecurityIdentifier($sidBytes, 0)
            if ($sid.Value -match '^S-1-5-21-.+-500$') {
                $path = [string]$m.GetType().InvokeMember('ADsPath', 'GetProperty', $null, $m, $null)
                $local = $path -like "WinNT://*$env:COMPUTERNAME/*"
                if ($local) {
                    $user = [ADSI]$path
                    $flags = [int]$user.UserFlags.Value
                    $builtInEnabled = (($flags -band 2) -eq 0)
                    if ($builtInEnabled) { $counted++ }
                    continue
                }
            }
            $counted++
        }
        $result.Read = $true
        $result.TotalMembers = $total
        $result.CountedMembers = $counted
        $result.BuiltInAdministratorEnabled = $builtInEnabled
    }
    catch { Write-Verbose 'Administrators group members not readable.' }
    return [pscustomobject]$result
}

function Get-PTCCPowerSettingValue {
    [CmdletBinding()]
    param([string]$SubGroup, [string]$Setting)
    if ([string]::IsNullOrWhiteSpace($env:SystemRoot)) { return $null }
    $exe = Join-Path $env:SystemRoot 'System32\powercfg.exe'
    if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) { $exe = Join-Path $env:SystemRoot 'Sysnative\powercfg.exe' }
    if (-not (Test-Path -LiteralPath $exe)) { return $null }
    try { $output = & $exe /query SCHEME_CURRENT $SubGroup $Setting 2>$null }
    catch { return $null }
    if ($LASTEXITCODE -ne 0 -or $null -eq $output) { return $null }
    $values = @()
    foreach ($line in @($output)) {
        if ($line -match ':\s*0x([0-9a-fA-F]+)\s*$') { $values += [Convert]::ToInt64($Matches[1], 16) }
    }
    if ($values.Count -lt 2) { return $null }
    return [pscustomobject]@{ AC = $values[$values.Count - 2]; DC = $values[$values.Count - 1] }
}

function Get-PTCCScreenLockFact {
    [CmdletBinding()]
    param()
    $inactivity = Get-PTCCRegistryValue -Key 'SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System' -Name 'InactivityTimeoutSecs'
    $polKey = 'Software\Policies\Microsoft\Windows\Control Panel\Desktop'
    $usrKey = 'Control Panel\Desktop'
    $active = Get-PTCCRegistryValue -Hive CurrentUser -Key $polKey -Name 'ScreenSaveActive'
    if ($null -eq $active) { $active = Get-PTCCRegistryValue -Hive CurrentUser -Key $usrKey -Name 'ScreenSaveActive' }
    $secure = Get-PTCCRegistryValue -Hive CurrentUser -Key $polKey -Name 'ScreenSaverIsSecure'
    if ($null -eq $secure) { $secure = Get-PTCCRegistryValue -Hive CurrentUser -Key $usrKey -Name 'ScreenSaverIsSecure' }
    $timeout = Get-PTCCRegistryValue -Hive CurrentUser -Key $polKey -Name 'ScreenSaveTimeOut'
    if ($null -eq $timeout) { $timeout = Get-PTCCRegistryValue -Hive CurrentUser -Key $usrKey -Name 'ScreenSaveTimeOut' }
    $exe = Get-PTCCRegistryValue -Hive CurrentUser -Key $usrKey -Name 'SCRNSAVE.EXE'

    $toInt = { param($v) $n = 0; if ($null -ne $v -and [int]::TryParse(([string]$v).Trim(), [ref]$n)) { $n } else { $null } }
    $sleep = Get-PTCCPowerSettingValue -SubGroup 'SUB_SLEEP' -Setting 'STANDBYIDLE'
    $consoleLock = Get-PTCCPowerSettingValue -SubGroup 'SUB_NONE' -Setting 'CONSOLELOCK'
    $screenSaverOn = ((& $toInt $active) -eq 1) -and -not [string]::IsNullOrWhiteSpace([string]$exe)
    if ($null -ne (Get-PTCCRegistryValue -Hive CurrentUser -Key $polKey -Name 'ScreenSaveActive')) { $screenSaverOn = ((& $toInt $active) -eq 1) }
    $sleepAc = $null; $sleepDc = $null; $lockAc = $null; $lockDc = $null
    if ($null -ne $sleep) { $sleepAc = $sleep.AC; $sleepDc = $sleep.DC }
    if ($null -ne $consoleLock) { $lockAc = $consoleLock.AC; $lockDc = $consoleLock.DC }
    return [pscustomobject]@{
        InactivityTimeoutSeconds = (& $toInt $inactivity)
        ScreenSaverActive        = $screenSaverOn
        ScreenSaverSecure        = ((& $toInt $secure) -eq 1)
        ScreenSaverTimeoutSeconds = (& $toInt $timeout)
        SleepAcSeconds           = $sleepAc
        SleepDcSeconds           = $sleepDc
        SignInOnWakeAc           = $lockAc
        SignInOnWakeDc           = $lockDc
    }
}

function Get-PTCCDeviceFact {
    [CmdletBinding()]
    param()
    Write-PTCCConsole '  Reading Windows version...' DarkGray
    $os = Get-PTCCOsFact
    Write-PTCCConsole '  Reading antivirus and EDR status...' DarkGray
    $defender = Get-PTCCDefenderFact
    $av = Get-PTCCSecurityCenterProduct -ClassName AntiVirusProduct
    $edr = Get-PTCCEdrFact
    Write-PTCCConsole '  Checking application names against the project lists...' DarkGray
    $apps = Get-PTCCInstalledAppName
    Write-PTCCConsole '  Reading BitLocker, firewall, Secure Boot and TPM...' DarkGray
    $bitLocker = Get-PTCCBitLockerFact
    $firewall = Get-PTCCFirewallFact
    $sbTpm = Get-PTCCSecureBootTpmFact
    Write-PTCCConsole '  Reading update history and restart status...' DarkGray
    $updates = Get-PTCCUpdateFact
    $reboot = Get-PTCCPendingRebootFact
    Write-PTCCConsole '  Reading local administrators and screen lock...' DarkGray
    $admins = Get-PTCCLocalAdminFact
    $lock = Get-PTCCScreenLockFact
    return [pscustomobject]@{
        ComputerName = $env:COMPUTERNAME
        Os           = $os
        Defender     = $defender
        Antivirus    = $av
        Edr          = $edr
        Apps         = $apps
        BitLocker    = $bitLocker
        Firewall     = $firewall
        SecureBootTpm = $sbTpm
        Updates      = $updates
        PendingReboot = $reboot
        LocalAdmins  = $admins
        ScreenLock   = $lock
    }
}

#endregion Data collection

#region Evaluation (pure functions, no system access)

function New-PTCCCheckResult {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Creates an in-memory result object only.')]
    [CmdletBinding()]
    param(
        [string]$Id, [string]$Name,
        [ValidateSet('Pass', 'Fail', 'Warning', 'NotChecked', 'Info')][string]$Result,
        [string]$Found, [string]$Required, [string]$Fix = ''
    )
    return [pscustomobject][ordered]@{ Id = $Id; Name = $Name; Result = $Result; Found = $Found; Required = $Required; Fix = $Fix }
}

function Format-PTCCDate {
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowNull()][object]$Date)
    if ($null -eq $Date) { return 'unknown' }
    return ([datetime]$Date).ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
}

function Test-PTCCOsVersion {
    [CmdletBinding()]
    param($Fact, $Policy)
    $os = $Fact.Os
    $min = [int]$Policy.MinimumOSBuild
    $ver = "$($os.Caption) $($os.DisplayVersion) (build $($os.Build).$($os.Ubr), $($os.EditionId))".Trim()
    $req = "Build $min or later"
    if ($min -ge 22000) { $req = "Windows 11 (build $min or later)" }
    if ($os.Build -le 0) { return New-PTCCCheckResult -Id 'OS.Version' -Name 'Windows version' -Result NotChecked -Found 'Windows build not readable' -Required $req -Fix 'Run the check again; if it repeats, send this report to your Protecon contact.' }
    if ($os.Build -ge $min) { return New-PTCCCheckResult -Id 'OS.Version' -Name 'Windows version' -Result Pass -Found $ver -Required $req }
    return New-PTCCCheckResult -Id 'OS.Version' -Name 'Windows version' -Result Fail -Found $ver -Required $req -Fix 'Upgrade the device to a Windows version that meets the project minimum, or use another device.'
}

function Test-PTCCOsSupport {
    [CmdletBinding()]
    param($Fact, $Policy, [datetime]$Today)
    $os = $Fact.Os
    $id = 'OS.Support'
    $name = 'Windows support status'
    if (-not $Policy.RequireSupportedRelease) { return New-PTCCCheckResult -Id $id -Name $name -Result Info -Found "$($os.DisplayVersion) $($os.EditionId)" -Required 'Not required by this project' }
    $req = 'Release still receiving Microsoft security updates'
    if ($os.Build -le 0) { return New-PTCCCheckResult -Id $id -Name $name -Result NotChecked -Found 'Windows release not readable' -Required $req -Fix 'Run the check again; if it repeats, send this report to your Protecon contact.' }
    if ($os.InstallationType -ne '' -and $os.InstallationType -ne 'Client') {
        return New-PTCCCheckResult -Id $id -Name $name -Result Warning -Found "$($os.Caption) ($($os.InstallationType))" -Required $req -Fix 'Server or other installation types are reviewed by Protecon; no action unless asked.'
    }
    $edition = [string]$os.EditionId
    $isLtsc = ($edition -match 'EnterpriseS|IoTEnterpriseS')
    if ($isLtsc) {
        $end = Get-PTCCLtscEndDate -Build $os.Build -EditionId $edition
        if ($null -eq $end) { return New-PTCCCheckResult -Id $id -Name $name -Result Warning -Found "LTSC build $($os.Build) ($edition)" -Required $req -Fix 'Protecon will confirm the support date of this LTSC release.' }
        if ($Today.Date -gt $end.Date) { return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found "LTSC build $($os.Build), support ended $(Format-PTCCDate $end)" -Required $req -Fix 'Move to a supported Windows release.' }
        return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found "LTSC build $($os.Build), supported until $(Format-PTCCDate $end)" -Required $req
    }
    if ($os.Build -gt 0 -and $os.Build -lt 22000) {
        $found = "Windows 10 $($os.DisplayVersion) (support ended 2025-10-14)"
        if ($Policy.AllowWindows10ESU) { return New-PTCCCheckResult -Id $id -Name $name -Result Warning -Found $found -Required 'Windows 10 accepted only with Extended Security Updates (ESU)' -Fix 'Confirm to your Protecon contact that this device is enrolled in Windows 10 ESU.' }
        return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found $found -Required $req -Fix 'Upgrade to a supported Windows 11 release.'
    }
    $enterprise = ($edition -match '^(Enterprise|EnterpriseN|EnterpriseG|EnterpriseGN|Education|EducationN|IoTEnterprise|IoTEnterpriseK|ServerRdsh)$')
    $class = 'HomePro'
    $classText = 'Home/Pro'
    if ($enterprise) { $class = 'Enterprise'; $classText = 'Enterprise/Education' }

    $table = @{}
    foreach ($row in (Get-PTCCLifecycleTable)) { $table[$row.Release] = $row }
    foreach ($k in $Policy.LifecycleOverrides.Keys) { $table[$k] = $Policy.LifecycleOverrides[$k] }

    $release = ([string]$os.DisplayVersion).ToUpperInvariant()
    if ($table.ContainsKey($release)) {
        $end = $table[$release][$class]
        $found = "$release $classText, updates until $(Format-PTCCDate $end)"
        if ($Today.Date -gt $end.Date) { return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found "$release $classText, updates ended $(Format-PTCCDate $end)" -Required $req -Fix 'Install the latest Windows 11 feature update (Settings > Windows Update).' }
        if (($end.Date - $Today.Date).TotalDays -le 30) { return New-PTCCCheckResult -Id $id -Name $name -Result Warning -Found $found -Required $req -Fix 'Updates end within 30 days; install the latest Windows 11 feature update.' }
        return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found $found -Required $req
    }
    $rank = ConvertTo-PTCCReleaseRank -Release $release
    $newest = -1
    foreach ($k in $table.Keys) { $r = ConvertTo-PTCCReleaseRank -Release $k; if ($r -gt $newest) { $newest = $r } }
    if ($rank -gt $newest) { return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found "$release $classText (newer than the built-in support table)" -Required $req }
    return New-PTCCCheckResult -Id $id -Name $name -Result Warning -Found "Release '$release' not in the support table" -Required $req -Fix 'Protecon will confirm the support status of this release.'
}

function Test-PTCCAntivirus {
    [CmdletBinding()]
    param($Fact, $Policy)
    $id = 'Security.Antivirus'
    $name = 'Antivirus'
    $enabled = New-Object System.Collections.Generic.List[string]
    foreach ($p in @($Fact.Antivirus.Products)) { if ($p.Enabled) { $enabled.Add($p.Name) } }
    if ($enabled.Count -eq 0 -and $Fact.Defender.Available -and $Fact.Defender.RealTimeProtectionEnabled) { $enabled.Add('Microsoft Defender Antivirus') }
    $req = 'Antivirus with real-time protection on'
    if (-not $Policy.RequireAntivirus) {
        $found = 'None reported'
        if ($enabled.Count -gt 0) { $found = ($enabled -join ', ') }
        return New-PTCCCheckResult -Id $id -Name $name -Result Info -Found $found -Required 'Not required by this project'
    }
    if ($enabled.Count -gt 0) { return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found (($enabled -join ', ') + ' (real-time protection on)') -Required $req }
    if (-not $Fact.Antivirus.Available -and -not $Fact.Defender.Available) { return New-PTCCCheckResult -Id $id -Name $name -Result NotChecked -Found 'Windows Security Center and Defender status not readable' -Required $req -Fix 'Run the check again from a console opened with Run as administrator.' }
    return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found 'No antivirus with real-time protection on' -Required $req -Fix 'Turn on real-time protection in Windows Security (Virus and threat protection), or install and enable your organization''s antivirus.'
}

function Test-PTCCSignatureAge {
    [CmdletBinding()]
    param($Fact, $Policy, [datetime]$Now)
    $id = 'Security.Signatures'
    $name = 'Antivirus signatures'
    $max = [double]$Policy.MaxSignatureAgeDays
    $req = "Updated within $max day(s)"
    if (-not $Policy.RequireAntivirus) { return New-PTCCCheckResult -Id $id -Name $name -Result Info -Found 'Not evaluated' -Required 'Not required by this project' }
    $d = $Fact.Defender
    $defenderPrimary = ($d.Available -and $d.RealTimeProtectionEnabled -and ($null -eq $d.RunningMode -or $d.RunningMode -eq 'Normal'))
    if ($defenderPrimary) {
        if ($null -eq $d.SignatureLastUpdated) { return New-PTCCCheckResult -Id $id -Name $name -Result NotChecked -Found 'Defender signature date not readable' -Required $req -Fix 'Open Windows Security > Virus and threat protection > Protection updates and select Check for updates.' }
        $age = [Math]::Round(($Now - [datetime]$d.SignatureLastUpdated).TotalDays, 1)
        if ($age -lt 0) { $age = 0 }
        $found = "Microsoft Defender, $age day(s) old (version $($d.SignatureVersion))"
        if ($age -le $max) { return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found $found -Required $req }
        return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found $found -Required $req -Fix 'Open Windows Security > Virus and threat protection > Protection updates and select Check for updates.'
    }
    $third = @($Fact.Antivirus.Products | Where-Object { $_.Enabled })
    if ($third.Count -gt 0) {
        $stale = @($third | Where-Object { $_.UpToDate -eq $false })
        $names = ($third | ForEach-Object { $_.Name }) -join ', '
        if ($stale.Count -eq 0) { return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found "$names reported up to date by Windows Security Center (age not exposed)" -Required $req }
        return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found "$names reported out of date by Windows Security Center" -Required $req -Fix 'Update the antivirus signatures from the antivirus console.'
    }
    return New-PTCCCheckResult -Id $id -Name $name -Result NotChecked -Found 'No active antivirus to read' -Required $req -Fix 'Fix the Antivirus check first.'
}

function Test-PTCCEdr {
    [CmdletBinding()]
    param($Fact, $Policy)
    $id = 'Security.EDR'
    $name = 'Endpoint detection and response (EDR)'
    $found = 'None detected'
    if (@($Fact.Edr.Found).Count -gt 0) { $found = (@($Fact.Edr.Found) -join ', ') }
    if (-not $Policy.RequireEDR) { return New-PTCCCheckResult -Id $id -Name $name -Result Info -Found $found -Required 'Not required by this project' }
    $req = 'A running, recognized EDR agent'
    if (@($Fact.Edr.Found).Count -gt 0) { return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found $found -Required $req }
    if (-not $Fact.Edr.ServicesRead) { return New-PTCCCheckResult -Id $id -Name $name -Result NotChecked -Found 'Service list not readable' -Required $req -Fix 'Run the check again from a console opened with Run as administrator.' }
    return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found $found -Required $req -Fix 'Install or start your organization''s EDR agent. If it is not recognized here, tell your Protecon contact its name.'
}

function Test-PTCCRequiredTool {
    [CmdletBinding()]
    param($Fact, $Policy)
    $id = 'Security.RequiredTools'
    $name = 'Required security tools'
    $items = Split-PTCCList -Text $Policy.RequiredSecurityTools
    if ($items.Count -eq 0) { return New-PTCCCheckResult -Id $id -Name $name -Result Info -Found 'Not evaluated' -Required 'None required by this project' }
    $candidates = New-Object System.Collections.Generic.List[string]
    foreach ($p in @($Fact.Antivirus.Products)) { if ($p.Enabled) { $candidates.Add($p.Name) } }
    if ($Fact.Defender.Available -and $Fact.Defender.RealTimeProtectionEnabled) { $candidates.Add('Microsoft Defender Antivirus') }
    foreach ($e in @($Fact.Edr.Found)) { $candidates.Add($e) }
    foreach ($n in @($Fact.Apps.Names)) { $candidates.Add($n) }
    foreach ($s in @($Fact.Edr.ServiceDisplayNames)) { $candidates.Add($s) }
    $matched = New-Object System.Collections.Generic.List[string]
    $missing = New-Object System.Collections.Generic.List[string]
    foreach ($item in $items) {
        $hit = $null
        foreach ($alt in ($item -split '\|')) {
            foreach ($c in $candidates) { if (Test-PTCCNameMatch -Name $c -Pattern $alt) { $hit = $c; break } }
            if ($null -ne $hit) { break }
        }
        if ($null -ne $hit) { $matched.Add("$item ($hit)") } else { $missing.Add($item) }
    }
    $req = ($items -join '; ')
    if ($missing.Count -eq 0) { return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found ($matched -join '; ') -Required $req }
    $found = 'Missing: ' + ($missing -join '; ')
    if ($matched.Count -gt 0) { $found = $found + '. Found: ' + ($matched -join '; ') }
    if (-not $Fact.Apps.Read -and -not $Fact.Edr.ServicesRead) { return New-PTCCCheckResult -Id $id -Name $name -Result NotChecked -Found 'Installed applications and services not readable' -Required $req -Fix 'Run the check again from a console opened with Run as administrator.' }
    return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found $found -Required $req -Fix 'Install and turn on the missing tools listed, then run the check again.'
}

function Test-PTCCBannedApp {
    [CmdletBinding()]
    param($Fact, $Policy)
    $id = 'Apps.Banned'
    $name = 'Banned applications'
    $patterns = Split-PTCCList -Text $Policy.BannedApplications
    if ($patterns.Count -eq 0) { return New-PTCCCheckResult -Id $id -Name $name -Result Info -Found 'Not evaluated' -Required 'None banned by this project' }
    $req = 'None of: ' + ($patterns -join '; ')
    if (-not $Fact.Apps.Read) { return New-PTCCCheckResult -Id $id -Name $name -Result NotChecked -Found 'Installed applications not readable' -Required $req -Fix 'Run the check again from a console opened with Run as administrator.' }
    $hits = New-Object System.Collections.Generic.List[string]
    foreach ($n in @($Fact.Apps.Names)) {
        foreach ($p in $patterns) { if (Test-PTCCNameMatch -Name $n -Pattern $p) { if (-not $hits.Contains($n)) { $hits.Add($n) }; break } }
    }
    if ($hits.Count -eq 0) { return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found 'None found' -Required $req }
    return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found ('Found: ' + ($hits -join '; ')) -Required $req -Fix 'Uninstall the applications listed (Settings > Apps > Installed apps), then run the check again.'
}

function Test-PTCCBitLocker {
    [CmdletBinding()]
    param($Fact, $Policy)
    $id = 'Device.BitLocker'
    $name = 'BitLocker (system drive)'
    $b = $Fact.BitLocker
    $found = "$($b.Drive) $($b.Status); source: $($b.Method)"
    if (-not $Policy.RequireBitLocker) { return New-PTCCCheckResult -Id $id -Name $name -Result Info -Found $found -Required 'Not required by this project' }
    $req = 'BitLocker protection on'
    switch ($b.Status) {
        'On' { return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found $found -Required $req }
        'Encrypting' { return New-PTCCCheckResult -Id $id -Name $name -Result Warning -Found $found -Required $req -Fix 'Encryption is in progress; run the check again when it finishes.' }
        'Suspended' { return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found $found -Required $req -Fix 'Resume BitLocker protection (Control Panel > BitLocker Drive Encryption > Resume protection).' }
        'Unknown' { return New-PTCCCheckResult -Id $id -Name $name -Result NotChecked -Found $found -Required $req -Fix 'Run the check again from a console opened with Run as administrator.' }
        default { return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found $found -Required $req -Fix 'Turn on BitLocker (or Device encryption) for the system drive and keep the recovery key safe.' }
    }
}

function Test-PTCCFirewall {
    [CmdletBinding()]
    param($Fact, $Policy)
    $id = 'Device.Firewall'
    $name = 'Firewall'
    $f = $Fact.Firewall
    $parts = New-Object System.Collections.Generic.List[string]
    $off = New-Object System.Collections.Generic.List[string]
    $unknown = $false
    foreach ($p in @($f.Profiles)) {
        $state = 'unknown'
        if ($p.Enabled -eq $true) { $state = 'on' } elseif ($p.Enabled -eq $false) { $state = 'off'; $off.Add($p.Name) } else { $unknown = $true }
        $parts.Add("$($p.Name) $state")
    }
    $third = @($f.ThirdParty.Products | Where-Object { $_.Enabled -and $_.Name -notmatch 'Windows|Microsoft' })
    $found = 'Windows Firewall: ' + ($parts -join ', ')
    if ($third.Count -gt 0) { $found = $found + '; also ' + (($third | ForEach-Object { $_.Name }) -join ', ') }
    if (-not $Policy.RequireFirewall) { return New-PTCCCheckResult -Id $id -Name $name -Result Info -Found $found -Required 'Not required by this project' }
    $req = 'Firewall on for all network profiles'
    if ($off.Count -eq 0 -and -not $unknown -and @($f.Profiles).Count -gt 0) { return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found $found -Required $req }
    if ($third.Count -gt 0) { return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found $found -Required $req }
    if ($off.Count -gt 0) { return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found $found -Required $req -Fix ('Turn on the firewall for: ' + ($off -join ', ') + ' (Windows Security > Firewall and network protection).') }
    return New-PTCCCheckResult -Id $id -Name $name -Result NotChecked -Found $found -Required $req -Fix 'Run the check again from a console opened with Run as administrator.'
}

function Test-PTCCSecureBoot {
    [CmdletBinding()]
    param($Fact, $Policy)
    $id = 'Device.SecureBoot'
    $name = 'Secure Boot'
    $s = $Fact.SecureBootTpm
    $state = 'unknown'
    if ($s.SecureBoot -eq $true) { $state = 'on' } elseif ($s.SecureBoot -eq $false) { $state = 'off' }
    $found = "Secure Boot $state, firmware $($s.Firmware)"
    if (-not $Policy.RequireSecureBoot) { return New-PTCCCheckResult -Id $id -Name $name -Result Info -Found $found -Required 'Not required by this project' }
    $req = 'Secure Boot on (UEFI)'
    if ($s.SecureBoot -eq $true) { return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found $found -Required $req }
    if ($s.SecureBoot -eq $false) { return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found $found -Required $req -Fix 'Turn on Secure Boot in the device firmware (UEFI) settings; ask your IT support if unsure.' }
    return New-PTCCCheckResult -Id $id -Name $name -Result NotChecked -Found $found -Required $req -Fix 'Run the check again from a console opened with Run as administrator.'
}

function Test-PTCCTpm {
    [CmdletBinding()]
    param($Fact, $Policy)
    $id = 'Device.TPM'
    $name = 'TPM'
    $s = $Fact.SecureBootTpm
    $min = [double]$Policy.MinimumTPMVersion
    $found = 'Not detected'
    if ($s.TpmPresent -eq $true) {
        $ready = 'ready'
        if ($s.TpmReady -eq $false) { $ready = 'not ready' } elseif ($null -eq $s.TpmReady) { $ready = 'state unknown' }
        $verText = [string]$s.TpmVersion
        if ([string]::IsNullOrWhiteSpace($verText)) { $verText = '(version unknown)' }
        $found = "TPM $verText, $ready; source: $($s.TpmMethod)"
    }
    elseif ($null -eq $s.TpmPresent) { $found = 'Not readable' }
    if (-not $Policy.RequireTPM) { return New-PTCCCheckResult -Id $id -Name $name -Result Info -Found $found -Required 'Not required by this project' }
    $req = 'TPM {0} or later, enabled' -f $min.ToString('0.0', [Globalization.CultureInfo]::InvariantCulture)
    if ($null -eq $s.TpmPresent) { return New-PTCCCheckResult -Id $id -Name $name -Result NotChecked -Found $found -Required $req -Fix 'Run the check again from a console opened with Run as administrator.' }
    if ($s.TpmPresent -ne $true) {
        $fix = 'Turn on the TPM (often called PTT or fTPM) in the device firmware settings.'
        if ([string]$s.TpmMethod -like 'Standard user*') { $fix += ' If tpm.msc already shows a TPM that is ready for use, run the check again from a console opened with Run as administrator.' }
        return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found $found -Required $req -Fix $fix
    }
    if ([string]::IsNullOrWhiteSpace([string]$s.TpmVersion)) { return New-PTCCCheckResult -Id $id -Name $name -Result NotChecked -Found $found -Required $req -Fix 'The TPM version could not be read; run the check again from a console opened with Run as administrator.' }
    $ver = 0.0
    [void][double]::TryParse([string]$s.TpmVersion, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$ver)
    if ($ver -lt $min) { return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found $found -Required $req -Fix 'This device''s TPM is older than the project requires; use another device.' }
    if ($s.TpmReady -eq $false) { return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found $found -Required $req -Fix 'Open tpm.msc (or Windows Security > Device security) and make sure the TPM is ready for use.' }
    return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found $found -Required $req
}

function Test-PTCCUpdate {
    [CmdletBinding()]
    param($Fact, $Policy, [datetime]$Now)
    $id = 'OS.Updates'
    $name = 'Windows updates'
    $u = $Fact.Updates
    $max = [double]$Policy.MaxDaysSinceLastUpdate
    $req = "Latest Windows update installed within $max days"
    $date = $u.LastQualityUpdate
    $label = 'cumulative update'
    if ($null -eq $date) { $date = $u.LastAnyUpdate; $label = 'update' }
    if ($null -eq $date) { return New-PTCCCheckResult -Id $id -Name $name -Result NotChecked -Found "No update date found ($($u.Source))" -Required $req -Fix 'Open Settings > Windows Update, install all updates, restart, and run the check again.' }
    $days = [Math]::Floor(($Now - [datetime]$date).TotalDays)
    if ($days -lt 0) { $days = 0 }
    $found = "Last $label installed $(Format-PTCCDate $date) ($days day(s) ago; $($u.Source))"
    if ($days -le $max) {
        if ($label -eq 'update') { return New-PTCCCheckResult -Id $id -Name $name -Result Warning -Found $found -Required $req -Fix 'Could not identify the last cumulative update; Protecon will review.' }
        return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found $found -Required $req
    }
    return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found $found -Required $req -Fix 'Open Settings > Windows Update, install all updates, restart, and run the check again.'
}

function Test-PTCCPendingReboot {
    [CmdletBinding()]
    param($Fact, $Policy)
    $id = 'OS.PendingRestart'
    $name = 'Pending restart'
    $r = $Fact.PendingReboot
    $req = 'No restart waiting to finish updates'
    if (-not $r.Pending) { return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found 'None' -Required $req }
    $found = 'Restart waiting: ' + (@($r.Reasons) -join ', ')
    $result = 'Warning'
    if ($Policy.FailOnPendingReboot) { $result = 'Fail' }
    return New-PTCCCheckResult -Id $id -Name $name -Result $result -Found $found -Required $req -Fix 'Restart the device to finish installing updates, then run the check again.'
}

function Test-PTCCLocalAdmin {
    [CmdletBinding()]
    param($Fact, $Policy)
    $id = 'Accounts.LocalAdmins'
    $name = 'Local administrators'
    $a = $Fact.LocalAdmins
    $userText = 'no'
    if ($a.CurrentUserIsAdmin) { $userText = 'yes' }
    $found = "Your account is an administrator: $userText"
    if ($a.Read) {
        $bi = 'unknown'
        if ($a.BuiltInAdministratorEnabled -eq $true) { $bi = 'enabled' } elseif ($a.BuiltInAdministratorEnabled -eq $false) { $bi = 'disabled' }
        $found = "$found; Administrators group: $($a.CountedMembers) active member(s) of $($a.TotalMembers); built-in Administrator account $bi"
    }
    $maxAdmins = [int]$Policy.MaxLocalAdministrators
    $reqParts = New-Object System.Collections.Generic.List[string]
    if (-not $Policy.AllowUserLocalAdmin) { $reqParts.Add('Daily account is not an administrator') }
    if ($maxAdmins -gt 0) { $reqParts.Add("At most $maxAdmins active administrator(s)") }
    if ($reqParts.Count -eq 0) { return New-PTCCCheckResult -Id $id -Name $name -Result Info -Found $found -Required 'Reported only; no limit set by this project' }
    $req = $reqParts -join '; '
    $fails = New-Object System.Collections.Generic.List[string]
    if (-not $Policy.AllowUserLocalAdmin -and $a.CurrentUserIsAdmin) { $fails.Add('Use a standard (non-administrator) account for project work.') }
    if ($maxAdmins -gt 0) {
        if (-not $a.Read) { return New-PTCCCheckResult -Id $id -Name $name -Result NotChecked -Found $found -Required $req -Fix 'Run the check again from a console opened with Run as administrator.' }
        if ($a.CountedMembers -gt $maxAdmins) { $fails.Add('Remove administrator rights from accounts that do not need them.') }
    }
    if ($fails.Count -eq 0) { return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found $found -Required $req }
    return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found $found -Required $req -Fix ($fails -join ' ')
}

function Test-PTCCScreenLock {
    [CmdletBinding()]
    param($Fact, $Policy)
    $id = 'Device.ScreenLock'
    $name = 'Screen lock'
    $l = $Fact.ScreenLock
    $max = [double]$Policy.MaxScreenLockMinutes
    $maxSec = $max * 60
    $req = "Locks after $max minute(s) or less of inactivity"
    if ($max -le 0) { return New-PTCCCheckResult -Id $id -Name $name -Result Info -Found 'Not evaluated' -Required 'Not required by this project' }
    $fmt = { param($s) if ($null -eq $s -or $s -le 0) { 'never' } else { '{0} min' -f [Math]::Round($s / 60, 1) } }
    if ($null -ne $l.InactivityTimeoutSeconds -and $l.InactivityTimeoutSeconds -gt 0 -and $l.InactivityTimeoutSeconds -le $maxSec) {
        return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found "Machine inactivity limit $(& $fmt $l.InactivityTimeoutSeconds)" -Required $req
    }
    if ($l.ScreenSaverActive -and $l.ScreenSaverSecure -and $null -ne $l.ScreenSaverTimeoutSeconds -and $l.ScreenSaverTimeoutSeconds -gt 0 -and $l.ScreenSaverTimeoutSeconds -le $maxSec) {
        return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found "Screen saver with sign-in after $(& $fmt $l.ScreenSaverTimeoutSeconds)" -Required $req
    }
    $sleepWorst = $null
    if ($null -ne $l.SleepAcSeconds -and $null -ne $l.SleepDcSeconds) {
        if ($l.SleepAcSeconds -eq 0 -or $l.SleepDcSeconds -eq 0) { $sleepWorst = 0 } else { $sleepWorst = [Math]::Max($l.SleepAcSeconds, $l.SleepDcSeconds) }
    }
    $signIn = ($l.SignInOnWakeAc -ne 0 -and $l.SignInOnWakeDc -ne 0)
    if ($null -ne $sleepWorst -and $sleepWorst -gt 0 -and $sleepWorst -le $maxSec -and $signIn) {
        return New-PTCCCheckResult -Id $id -Name $name -Result Pass -Found "Device sleeps after $(& $fmt $sleepWorst) and asks for sign-in on wake" -Required $req
    }
    $foundParts = New-Object System.Collections.Generic.List[string]
    $foundParts.Add("inactivity limit $(& $fmt $l.InactivityTimeoutSeconds)")
    $ss = 'off'
    if ($l.ScreenSaverActive) { $ss = "on after $(& $fmt $l.ScreenSaverTimeoutSeconds)"; if (-not $l.ScreenSaverSecure) { $ss = "$ss without sign-in" } }
    $foundParts.Add("screen saver $ss")
    $foundParts.Add("sleep $(& $fmt $sleepWorst)")
    return New-PTCCCheckResult -Id $id -Name $name -Result Fail -Found ($foundParts -join '; ') -Required $req -Fix "Set the screen saver (Settings > Personalization > Lock screen > Screen saver) to $max minute(s) or less with 'On resume, display logon screen', or set the device to sleep within $max minute(s)."
}

function Get-PTCCCheckResultSet {
    [CmdletBinding()]
    [OutputType([object[]])]
    param($Fact, $Policy, [datetime]$Now)
    $results = New-Object System.Collections.Generic.List[object]
    $results.Add((Test-PTCCOsVersion -Fact $Fact -Policy $Policy))
    $results.Add((Test-PTCCOsSupport -Fact $Fact -Policy $Policy -Today $Now))
    $results.Add((Test-PTCCUpdate -Fact $Fact -Policy $Policy -Now $Now))
    $results.Add((Test-PTCCPendingReboot -Fact $Fact -Policy $Policy))
    $results.Add((Test-PTCCAntivirus -Fact $Fact -Policy $Policy))
    $results.Add((Test-PTCCSignatureAge -Fact $Fact -Policy $Policy -Now $Now))
    $results.Add((Test-PTCCEdr -Fact $Fact -Policy $Policy))
    $results.Add((Test-PTCCRequiredTool -Fact $Fact -Policy $Policy))
    $results.Add((Test-PTCCBannedApp -Fact $Fact -Policy $Policy))
    $results.Add((Test-PTCCBitLocker -Fact $Fact -Policy $Policy))
    $results.Add((Test-PTCCFirewall -Fact $Fact -Policy $Policy))
    $results.Add((Test-PTCCSecureBoot -Fact $Fact -Policy $Policy))
    $results.Add((Test-PTCCTpm -Fact $Fact -Policy $Policy))
    $results.Add((Test-PTCCLocalAdmin -Fact $Fact -Policy $Policy))
    $results.Add((Test-PTCCScreenLock -Fact $Fact -Policy $Policy))
    return , $results.ToArray()
}

function Get-PTCCOverallResult {
    [CmdletBinding()]
    [OutputType([string])]
    param([object[]]$Results, [bool]$TreatNotCheckedAsFail)
    $fail = @($Results | Where-Object { $_.Result -eq 'Fail' }).Count
    $nc = @($Results | Where-Object { $_.Result -eq 'NotChecked' }).Count
    $warn = @($Results | Where-Object { $_.Result -eq 'Warning' }).Count
    if ($fail -gt 0 -or ($TreatNotCheckedAsFail -and $nc -gt 0)) { return 'Fail' }
    if ($warn -gt 0 -or $nc -gt 0) { return 'Pass with warnings' }
    return 'Pass'
}

#endregion Evaluation

#region Consent and partner details

function Get-PTCCConsentStatement {
    [CmdletBinding()]
    [OutputType([object[]])]
    param()
    return @(
        'This check is read-only. It changes no settings, installs nothing and makes no network connections.',
        'It collects only the following, and saves it in files on this device:',
        '  - Your organization, your name and (optional) email, as you enter them',
        '  - Device name, Windows version, edition and build',
        '  - Antivirus and EDR product names and whether they are on and up to date',
        '  - Names of installed applications that match the project''s required or banned lists (not a full software list)',
        '  - BitLocker status of the system drive, firewall status, Secure Boot and TPM status',
        '  - Date of the last Windows update and whether a restart is waiting',
        '  - Number of local administrator accounts and whether your account is one (no account names)',
        '  - Screen lock and sleep settings',
        '  - Date and time of the check',
        'It does not read files, documents, email, browsing history, passwords, network addresses or serial numbers.',
        'Nothing is sent anywhere. You decide whether to upload the report to ProteconCorp, LLC through the project link.'
    )
}

function Request-PTCCConsent {
    [CmdletBinding()]
    param([switch]$AcceptConsent)
    Write-PTCCConsole ''
    Write-PTCCConsole 'ProteconCorp, LLC - Partner device check' White
    Write-PTCCConsole '----------------------------------------' DarkGray
    foreach ($line in (Get-PTCCConsentStatement)) { Write-PTCCConsole $line }
    Write-PTCCConsole ''
    if ($AcceptConsent) {
        Write-PTCCConsole 'Consent given with -AcceptConsent.' Green
        return [pscustomobject]@{ Accepted = $true; Method = 'Parameter'; AcceptedUtc = [datetime]::UtcNow }
    }
    if (-not [Environment]::UserInteractive) {
        return [pscustomobject]@{ Accepted = $false; Method = 'NonInteractive'; AcceptedUtc = $null }
    }
    $answer = Read-Host 'Type YES to agree and run the check, or anything else to stop'
    if (([string]$answer).Trim().ToUpperInvariant() -eq 'YES') {
        return [pscustomobject]@{ Accepted = $true; Method = 'Prompt'; AcceptedUtc = [datetime]::UtcNow }
    }
    return [pscustomobject]@{ Accepted = $false; Method = 'Prompt'; AcceptedUtc = $null }
}

function Read-PTCCPartnerDetail {
    [CmdletBinding()]
    param([string]$Organization, [string]$Name, [string]$Email, [switch]$AskEmail)
    $interactive = [Environment]::UserInteractive
    if ([string]::IsNullOrWhiteSpace($Organization) -and $interactive) { $Organization = Read-Host 'Your organization' }
    if ([string]::IsNullOrWhiteSpace($Name) -and $interactive) { $Name = Read-Host 'Your name' }
    if ($AskEmail -and $interactive) { $Email = Read-Host 'Your email (optional, press Enter to skip)' }
    $Organization = ([string]$Organization).Trim()
    $Name = ([string]$Name).Trim()
    $Email = ([string]$Email).Trim()
    if ($Organization -eq '' -or $Name -eq '') { throw 'Organization and name are required (use -PartnerOrganization and -PartnerName).' }
    if ($Organization.Length -gt 120 -or $Name.Length -gt 120) { throw 'Organization and name must be 120 characters or fewer.' }
    if ($Email -ne '' -and $Email -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { throw "Email '$Email' is not a valid address." }
    return [pscustomobject]@{ Organization = $Organization; Name = $Name; Email = $Email }
}

#endregion Consent and partner details

#region Report output

function ConvertTo-PTCCHtmlText {
    [CmdletBinding()]
    [OutputType([string])]
    param([AllowNull()][object]$Value)
    return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}

function Get-PTCCLogoHtml {
    [CmdletBinding()]
    [OutputType([string])]
    param($Policy, [string]$PolicyFolder)
    $file = [string]$Policy.LogoFile
    if ([string]::IsNullOrWhiteSpace($file) -or [string]::IsNullOrWhiteSpace($PolicyFolder)) { return '' }
    $path = $file
    if (-not [IO.Path]::IsPathRooted($path)) { $path = Join-Path $PolicyFolder $path }
    $path = Resolve-PTCCPath -Path $path
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { Write-Warning "LogoFile not found: $path (report uses the text heading)."; return '' }
    $ext = [IO.Path]::GetExtension($path).ToLowerInvariant()
    $types = @{ '.png' = 'image/png'; '.jpg' = 'image/jpeg'; '.jpeg' = 'image/jpeg'; '.svg' = 'image/svg+xml' }
    if (-not $types.ContainsKey($ext)) { Write-Warning 'LogoFile must be .png, .jpg or .svg (report uses the text heading).'; return '' }
    $bytes = [IO.File]::ReadAllBytes($path)
    if ($bytes.Length -gt 524288) { Write-Warning 'LogoFile is larger than 512 KB (report uses the text heading).'; return '' }
    return '<img class="logo" alt="ProteconCorp, LLC" src="data:' + $types[$ext] + ';base64,' + [Convert]::ToBase64String($bytes) + '">'
}

function ConvertTo-PTCCHtmlReport {
    [CmdletBinding()]
    [OutputType([string])]
    param($Report, [string]$LogoHtml)
    $e = { param($v) ConvertTo-PTCCHtmlText $v }
    $colors = @{ 'Pass' = '#1e7b34'; 'Fail' = $script:PTCCBrandRed; 'Warning' = '#b26a00'; 'NotChecked' = '#5f6368'; 'Info' = '#2f5d8a' }
    $overallColor = '#1e7b34'
    if ($Report.Overall -eq 'Fail') { $overallColor = $script:PTCCBrandRed } elseif ($Report.Overall -ne 'Pass') { $overallColor = '#b26a00' }

    $rows = New-Object Text.StringBuilder
    foreach ($c in $Report.Checks) {
        $badge = '<span class="badge" style="background:' + $colors[$c.Result] + '">' + (& $e $c.Result) + '</span>'
        $fix = ''
        if ($c.Fix -ne '' -and $c.Result -ne 'Pass' -and $c.Result -ne 'Info') { $fix = '<div class="fix">' + (& $e $c.Fix) + '</div>' }
        [void]$rows.Append('<tr><td class="name">' + (& $e $c.Name) + '</td><td>' + $badge + '</td><td>' + (& $e $c.Found) + $fix + '</td><td>' + (& $e $c.Required) + '</td></tr>')
    }
    $consentItems = New-Object Text.StringBuilder
    $inList = $false
    foreach ($line in (Get-PTCCConsentStatement)) {
        if ($line.StartsWith('  -')) {
            if (-not $inList) { [void]$consentItems.Append('<ul>'); $inList = $true }
            [void]$consentItems.Append('<li>' + (& $e ($line.Substring(3).Trim())) + '</li>')
        }
        else {
            if ($inList) { [void]$consentItems.Append('</ul>'); $inList = $false }
            [void]$consentItems.Append('<p>' + (& $e $line) + '</p>')
        }
    }
    if ($inList) { [void]$consentItems.Append('</ul>') }

    $heading = '<div class="wordmark">PROTECON<span>CORP, LLC</span></div>'
    if (-not [string]::IsNullOrWhiteSpace($LogoHtml)) { $heading = $LogoHtml }
    $project = $Report.Project.Name
    if ([string]::IsNullOrWhiteSpace($project)) { $project = 'Not named in policy' }
    $code = $Report.Project.Code
    if (-not [string]::IsNullOrWhiteSpace($code)) { $project = "$project ($code)" }
    $email = $Report.Partner.Email
    if ([string]::IsNullOrWhiteSpace($email)) { $email = '-' }
    $policySource = $Report.Project.PolicySource
    if ($Report.Project.PolicyFile -ne '') { $policySource = "$($Report.Project.PolicyFile) (SHA-256 $($Report.Project.PolicyHash.Substring(0, 12))...)" }
    $c = $Report.Counts
    $counts = "Pass $($c.Pass) &middot; Fail $($c.Fail) &middot; Warning $($c.Warning) &middot; Not checked $($c.NotChecked) &middot; Info $($c.Info)"
    $elev = 'No'
    if ($Report.RunContext.Elevated) { $elev = 'Yes' }

    $html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Partner Device Security Report - $(& $e $Report.Device.ComputerName)</title>
<style>
body { font-family: 'Segoe UI', Arial, sans-serif; color: #111; margin: 0; background: #f4f4f4; font-size: 14px; }
.page { max-width: 1050px; margin: 0 auto; background: #fff; }
header { background: #111; color: #fff; padding: 20px 32px; border-bottom: 6px solid $($script:PTCCBrandRed); display: flex; justify-content: space-between; align-items: center; }
.wordmark { font-weight: 800; font-size: 26px; letter-spacing: 2px; }
.wordmark span { color: $($script:PTCCBrandRed); font-size: 15px; margin-left: 8px; letter-spacing: 1px; }
.logo { max-height: 56px; background: #fff; padding: 4px; }
header .title { text-align: right; font-size: 18px; font-weight: 600; }
header .title small { display: block; font-size: 12px; font-weight: 400; color: #ccc; }
main { padding: 24px 32px; }
.overall { border-left: 8px solid $overallColor; background: #fafafa; padding: 14px 18px; margin-bottom: 20px; }
.overall .result { font-size: 24px; font-weight: 700; color: $overallColor; }
h2 { font-size: 16px; border-bottom: 2px solid $($script:PTCCBrandRed); padding-bottom: 4px; margin-top: 28px; }
table { border-collapse: collapse; width: 100%; }
.info td { padding: 4px 10px 4px 0; vertical-align: top; }
.info td:first-child { color: #555; width: 210px; }
.checks th { background: #111; color: #fff; text-align: left; padding: 8px; font-weight: 600; }
.checks td { border-bottom: 1px solid #ddd; padding: 8px; vertical-align: top; }
.checks td.name { font-weight: 600; width: 190px; }
.badge { color: #fff; padding: 2px 8px; border-radius: 3px; font-size: 12px; font-weight: 600; white-space: nowrap; }
.fix { margin-top: 6px; color: $($script:PTCCBrandRed); font-size: 13px; }
ul { margin: 6px 0; padding-left: 20px; }
footer { border-top: 1px solid #ddd; padding: 14px 32px 24px; color: #555; font-size: 12px; }
@media print { body { background: #fff; } header { -webkit-print-color-adjust: exact; print-color-adjust: exact; } .badge { -webkit-print-color-adjust: exact; print-color-adjust: exact; } }
</style>
</head>
<body>
<div class="page">
<header>
$heading
<div class="title">Partner Device Security Report<small>Generated $(& $e $Report.GeneratedLocal)</small></div>
</header>
<main>
<div class="overall"><div class="result">$(& $e $Report.Overall)</div><div>$counts</div></div>
<h2>Project and partner</h2>
<table class="info">
<tr><td>Project</td><td>$(& $e $project)</td></tr>
<tr><td>Partner organization</td><td>$(& $e $Report.Partner.Organization)</td></tr>
<tr><td>Checked by</td><td>$(& $e $Report.Partner.Name)</td></tr>
<tr><td>Email</td><td>$(& $e $email)</td></tr>
<tr><td>Policy</td><td>$(& $e $policySource)</td></tr>
<tr><td>Report ID</td><td>$(& $e $Report.ReportId)</td></tr>
</table>
<h2>Device</h2>
<table class="info">
<tr><td>Device name</td><td>$(& $e $Report.Device.ComputerName)</td></tr>
<tr><td>Windows</td><td>$(& $e $Report.Device.Windows)</td></tr>
<tr><td>Run as administrator</td><td>$elev</td></tr>
</table>
<h2>Checks</h2>
<table class="checks">
<tr><th>Check</th><th>Result</th><th>Found</th><th>Required</th></tr>
$($rows.ToString())
</table>
<h2>Consent and data collected</h2>
<p>Consent given $(& $e $Report.Consent.AcceptedLocal) ($(& $e $Report.Consent.Method)).</p>
$($consentItems.ToString())
</main>
<footer>
Prepared by ProteconCorp, LLC proprietary tooling. Questions: <a href="mailto:$(& $e $Report.Project.ContactEmail)">$(& $e $Report.Project.ContactEmail)</a>.<br>
Results reflect the device settings at the time of the check. Send the SHA-256 hash of the report package to ProteconCorp, LLC separately from the upload.
</footer>
</div>
</body>
</html>
"@
    return $html
}

#endregion Report output

#region Verify mode

function Invoke-PTCCVerify {
    [CmdletBinding()]
    [OutputType([int])]
    param([string]$Package, [string]$Hash)
    $path = Resolve-PTCCPath -Path $Package
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { Write-PTCCConsole "Package not found: $path" Red; return 5 }
    $actual = Get-PTCCSha256 -Path $path
    Write-PTCCConsole "File   : $path"
    Write-PTCCConsole "SHA-256: $actual"
    $code = 0
    if (-not [string]::IsNullOrWhiteSpace($Hash)) {
        $expected = ($Hash -replace '[\s-]', '').ToUpperInvariant()
        if ($expected -eq $actual) { Write-PTCCConsole 'Hash   : MATCHES the hash the partner sent' Green }
        else { Write-PTCCConsole "Hash   : DOES NOT MATCH (expected $expected)" Red; $code = 5 }
    }
    else { Write-PTCCConsole 'Hash   : no -ExpectedHash given; compare the value above with the hash the partner sent.' Yellow }

    $json = $null
    try {
        if ([IO.Path]::GetExtension($path).ToLowerInvariant() -eq '.zip') {
            Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
            Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
            $zip = [IO.Compression.ZipFile]::OpenRead($path)
            try {
                $entry = $zip.Entries | Where-Object { $_.Name -like '*.json' } | Select-Object -First 1
                if ($null -eq $entry) { throw 'No JSON report in the package.' }
                $reader = New-Object IO.StreamReader($entry.Open())
                try { $json = $reader.ReadToEnd() } finally { $reader.Dispose() }
            }
            finally { $zip.Dispose() }
        }
        else { $json = [IO.File]::ReadAllText($path) }
        $r = $json | ConvertFrom-Json
        Write-PTCCConsole ''
        Write-PTCCConsole "Overall : $($r.Overall)" White
        Write-PTCCConsole "Project : $($r.Project.Name) $($r.Project.Code)"
        Write-PTCCConsole "Partner : $($r.Partner.Organization) / $($r.Partner.Name) $($r.Partner.Email)"
        Write-PTCCConsole "Device  : $($r.Device.ComputerName) - $($r.Device.Windows)"
        Write-PTCCConsole "Created : $($r.GeneratedLocal) (tool $($r.Tool.Version), policy $($r.Project.PolicyFile) $($r.Project.PolicyHash))"
        foreach ($c in @($r.Checks)) {
            if ($c.Result -eq 'Pass' -or $c.Result -eq 'Info') { continue }
            $color = 'Yellow'
            if ($c.Result -eq 'Fail') { $color = 'Red' }
            Write-PTCCConsole ("  {0,-10} {1}: {2}" -f $c.Result, $c.Name, $c.Found) $color
        }
    }
    catch {
        Write-PTCCConsole "Could not read the report in the package: $($_.Exception.Message)" Red
        return 5
    }
    return $code
}

#endregion Verify mode

#region Main

function Invoke-PTCCMain {
    [CmdletBinding()]
    [OutputType([int])]
    param(
        [string]$PolicyPath, [string]$OutputPath,
        [string]$PartnerOrganization, [string]$PartnerName, [string]$PartnerEmail,
        [switch]$AcceptConsent, [switch]$OpenReport,
        [string]$VerifyPackage, [string]$ExpectedHash,
        [switch]$Version,
        [AllowNull()][Nullable[datetime]]$Now
    )
    if ($Version) { Write-PTCCConsole "$($script:PTCCToolName) $($script:PTCCToolVersion)"; return 0 }
    if (-not [string]::IsNullOrWhiteSpace($VerifyPackage)) { return (Invoke-PTCCVerify -Package $VerifyPackage -Hash $ExpectedHash) }

    if (-not (Test-PTCCIsWindows)) { Write-PTCCConsole 'This check runs on Windows only.' Red; return 4 }

    # Policy first, so a bad policy file stops before anything is asked or read.
    try { $loaded = Import-PTCCPolicy -Path $PolicyPath }
    catch { Write-PTCCConsole "Policy error: $($_.Exception.Message)" Red; return 2 }
    $policy = $loaded.Policy

    try {
        if ([string]::IsNullOrWhiteSpace($OutputPath)) {
            $OutputPath = [Environment]::GetFolderPath('Desktop')
            if ([string]::IsNullOrWhiteSpace($OutputPath) -or -not (Test-Path -LiteralPath $OutputPath)) { $OutputPath = [Environment]::GetFolderPath('MyDocuments') }
        }
        $outRoot = Resolve-PTCCPath -Path $OutputPath
        if (-not (Test-Path -LiteralPath $outRoot -PathType Container)) { throw "Output folder not found: $outRoot" }
    }
    catch { Write-PTCCConsole "Output error: $($_.Exception.Message)" Red; return 2 }

    $consent = Request-PTCCConsent -AcceptConsent:$AcceptConsent
    if (-not $consent.Accepted) {
        if ($consent.Method -eq 'NonInteractive') { Write-PTCCConsole 'No interactive console: run again with -AcceptConsent after reading the statement above.' Yellow }
        Write-PTCCConsole 'Consent not given. Nothing was read and no files were written.' Yellow
        return 3
    }

    $askEmail = -not $PSBoundParameters.ContainsKey('PartnerEmail')
    try { $partner = Read-PTCCPartnerDetail -Organization $PartnerOrganization -Name $PartnerName -Email $PartnerEmail -AskEmail:$askEmail }
    catch { Write-PTCCConsole "Input error: $($_.Exception.Message)" Red; return 2 }

    if ($null -eq $Now) { $Now = Get-Date }
    $nowValue = [datetime]$Now
    Write-PTCCConsole ''
    Write-PTCCConsole 'Checking this device (read-only)...' White
    try {
        $fact = Get-PTCCDeviceFact
        $checks = Get-PTCCCheckResultSet -Fact $fact -Policy $policy -Now $nowValue
    }
    catch { Write-PTCCConsole "Unexpected error while checking the device: $($_.Exception.Message)" Red; return 4 }

    $overall = Get-PTCCOverallResult -Results $checks -TreatNotCheckedAsFail ([bool]$policy.TreatNotCheckedAsFail)
    $counts = [ordered]@{}
    foreach ($r in @('Pass', 'Fail', 'Warning', 'NotChecked', 'Info')) { $counts[$r] = @($checks | Where-Object { $_.Result -eq $r }).Count }
    $os = $fact.Os
    $windowsText = ("$($os.Caption) $($os.DisplayVersion) build $($os.Build).$($os.Ubr) ($($os.EditionId), $($os.Architecture))").Trim()
    $acceptedLocal = ''
    if ($null -ne $consent.AcceptedUtc) { $acceptedLocal = ([datetime]$consent.AcceptedUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss zzz', [Globalization.CultureInfo]::InvariantCulture) }
    $elevated = [bool]$fact.LocalAdmins.Elevated

    $report = [ordered]@{
        SchemaVersion  = 1
        ReportId       = [guid]::NewGuid().ToString()
        Tool           = [ordered]@{ Name = $script:PTCCToolName; Version = $script:PTCCToolVersion }
        GeneratedLocal = $nowValue.ToString('yyyy-MM-dd HH:mm:ss zzz', [Globalization.CultureInfo]::InvariantCulture)
        GeneratedUtc   = $nowValue.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture)
        Project        = [ordered]@{
            Name         = [string]$policy.ProjectName
            Code         = [string]$policy.ProjectCode
            ContactEmail = [string]$policy.ContactEmail
            PolicySource = [string]$loaded.Info.Source
            PolicyFile   = [string]$loaded.Info.FileName
            PolicyHash   = [string]$loaded.Info.FileHash
        }
        Partner        = [ordered]@{ Organization = $partner.Organization; Name = $partner.Name; Email = $partner.Email }
        Consent        = [ordered]@{ Accepted = $true; Method = $consent.Method; StatementVersion = $script:PTCCConsentVersion; AcceptedLocal = $acceptedLocal }
        Device         = [ordered]@{ ComputerName = $fact.ComputerName; Windows = $windowsText; Build = $os.Build; Ubr = $os.Ubr; DisplayVersion = $os.DisplayVersion; EditionId = $os.EditionId }
        RunContext     = [ordered]@{ Elevated = $elevated; PSVersion = $PSVersionTable.PSVersion.ToString(); PSEdition = [string]$PSVersionTable.PSEdition; Is64BitProcess = [Environment]::Is64BitProcess }
        Overall        = $overall
        Counts         = $counts
        Checks         = $checks
        PolicyWarnings = @($loaded.Info.Warnings)
    }

    $safe = { param($t) ($t -replace '[^A-Za-z0-9_-]', '') }
    $codePart = & $safe ([string]$policy.ProjectCode)
    if ($codePart -eq '') { $codePart = 'Project' }
    $computerPart = & $safe ([string]$fact.ComputerName)
    if ($computerPart -eq '') { $computerPart = 'Device' }
    $baseName = 'PTCC-PartnerDeviceReport_{0}_{1}_{2}' -f $codePart, $computerPart, $nowValue.ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture)
    $runFolder = Join-Path $outRoot $baseName
    $suffix = 1
    while (Test-Path -LiteralPath $runFolder) { $suffix++; $runFolder = Join-Path $outRoot ("{0}_{1}" -f $baseName, $suffix) }

    try {
        [void](New-Item -ItemType Directory -Path $runFolder -ErrorAction Stop)
        $htmlPath = Join-Path $runFolder ($baseName + '.html')
        $jsonPath = Join-Path $runFolder ($baseName + '.json')
        $zipPath = Join-Path $runFolder ($baseName + '.zip')
        $hashPath = Join-Path $runFolder ($baseName + '.sha256.txt')
        $logoHtml = Get-PTCCLogoHtml -Policy $policy -PolicyFolder $loaded.Info.Folder
        Save-PTCCTextFile -Path $htmlPath -Content (ConvertTo-PTCCHtmlReport -Report ([pscustomobject]$report) -LogoHtml $logoHtml)
        Save-PTCCTextFile -Path $jsonPath -Content (ConvertTo-Json -InputObject $report -Depth 6)
        Compress-Archive -LiteralPath @($htmlPath, $jsonPath) -DestinationPath $zipPath -CompressionLevel Optimal -ErrorAction Stop
        $zipHash = Get-PTCCSha256 -Path $zipPath
        $hashText = @(
            "SHA-256 hashes, ProteconCorp, LLC partner device check, $($report.GeneratedLocal)",
            "$zipHash  $([IO.Path]::GetFileName($zipPath))",
            "$(Get-PTCCSha256 -Path $htmlPath)  $([IO.Path]::GetFileName($htmlPath))",
            "$(Get-PTCCSha256 -Path $jsonPath)  $([IO.Path]::GetFileName($jsonPath))"
        ) -join [Environment]::NewLine
        Save-PTCCTextFile -Path $hashPath -Content ($hashText + [Environment]::NewLine)
    }
    catch { Write-PTCCConsole "Could not write the report files: $($_.Exception.Message)" Red; return 2 }

    Write-PTCCConsole ''
    foreach ($c in $checks) {
        $color = 'Gray'
        switch ($c.Result) { 'Pass' { $color = 'Green' } 'Fail' { $color = 'Red' } 'Warning' { $color = 'Yellow' } 'NotChecked' { $color = 'Yellow' } }
        Write-PTCCConsole ("  {0,-10} {1}" -f $c.Result, $c.Name) $color
    }
    $overallColor = 'Green'
    if ($overall -eq 'Fail') { $overallColor = 'Red' } elseif ($overall -ne 'Pass') { $overallColor = 'Yellow' }
    Write-PTCCConsole ''
    Write-PTCCConsole "Overall result: $overall" $overallColor
    if ($counts['NotChecked'] -gt 0 -and -not $elevated) { Write-PTCCConsole 'Some checks could not be read. Running again from a console opened with Run as administrator usually fixes this.' Yellow }
    Write-PTCCConsole ''
    Write-PTCCConsole "Report folder: $runFolder" White
    Write-PTCCConsole "Upload this file: $([IO.Path]::GetFileName($zipPath))" White
    if (-not [string]::IsNullOrWhiteSpace([string]$policy.RequestFilesUrl)) { Write-PTCCConsole "Upload link     : $($policy.RequestFilesUrl)" White }
    Write-PTCCConsole "SHA-256 of the file (send separately, by email or Teams, to $($policy.ContactEmail)):" White
    Write-PTCCConsole "  $zipHash" Cyan
    if ($OpenReport) {
        try { Invoke-Item -LiteralPath $htmlPath } catch { Write-PTCCConsole "Could not open the report: $($_.Exception.Message)" Yellow }
    }
    if ($overall -eq 'Fail') { return 1 }
    return 0
}

#endregion Main

if ($MyInvocation.InvocationName -ne '.') {
    $exitCode = Invoke-PTCCMain @PSBoundParameters
    exit $exitCode
}

# End of Script
