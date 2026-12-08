# Offline mock tests for Get-PTCCPartnerDeviceReport.ps1 (no Windows, no system access).
# Run: pwsh -NoProfile -File ./Test-PTCCPartnerDeviceReport.ps1  (XLSX tests need python3 with openpyxl; skipped otherwise)
#Requires -Version 7.0
param([string]$ScriptPath = (Join-Path $PSScriptRoot 'Get-PTCCPartnerDeviceReport.ps1'))
$ErrorActionPreference = 'Stop'
. $ScriptPath

$script:pass = 0
$script:fail = 0
function Assert-That([string]$Name, [bool]$Condition, [string]$Detail = '') {
    if ($Condition) { $script:pass++; Write-Host "  PASS $Name" -ForegroundColor Green }
    else { $script:fail++; Write-Host "  FAIL $Name $Detail" -ForegroundColor Red }
}

$now = [datetime]::new(2026, 12, 8, 14, 0, 0)

function New-Fact {
    param([hashtable]$Over = @{})
    $f = [pscustomobject]@{
        ComputerName = 'PARTNER-LT01'
        Os = [pscustomobject]@{ Caption = 'Microsoft Windows 11 Pro'; Architecture = '64-bit'; Build = 26200; Ubr = 7309; DisplayVersion = '25H2'; EditionId = 'Professional'; InstallationType = 'Client' }
        Defender = [pscustomobject]@{ Available = $true; AntivirusEnabled = $true; RealTimeProtectionEnabled = $true; RunningMode = 'Normal'; SignatureLastUpdated = $now.AddHours(-20); SignatureVersion = '1.441.12.0'; TamperProtected = $true }
        Antivirus = [pscustomobject]@{ Available = $true; Products = @([pscustomobject]@{ Name = 'Windows Defender'; Enabled = $true; UpToDate = $true }) }
        Edr = [pscustomobject]@{ ServicesRead = $true; Found = @(); ServiceDisplayNames = @('Windows Defender Firewall', 'Microsoft Defender Antivirus Service') }
        Apps = [pscustomobject]@{ Read = $true; Names = @('Microsoft Edge', '7-Zip 24.08 (x64)', 'Microsoft Teams') }
        BitLocker = [pscustomobject]@{ Drive = 'C:'; Status = 'On'; Method = 'Administrator (BitLocker WMI)'; EncryptionMethod = 7 }
        Firewall = [pscustomobject]@{ Method = 'NetSecurity (active policy)'; Profiles = @([pscustomobject]@{ Name = 'Domain'; Enabled = $true }, [pscustomobject]@{ Name = 'Private'; Enabled = $true }, [pscustomobject]@{ Name = 'Public'; Enabled = $true }); ThirdParty = [pscustomobject]@{ Available = $true; Products = @() } }
        SecureBootTpm = [pscustomobject]@{ Firmware = 'UEFI'; SecureBoot = $true; TpmPresent = $true; TpmVersion = '2.0'; TpmReady = $true; TpmMethod = 'Administrator (TPM WMI)' }
        Updates = [pscustomobject]@{ LastQualityUpdate = $now.AddDays(-12); LastAnyUpdate = $now.AddDays(-2); Source = 'Windows Update history' }
        PendingReboot = [pscustomobject]@{ Pending = $false; Reasons = @() }
        LocalAdmins = [pscustomobject]@{ Read = $true; TotalMembers = 2; CountedMembers = 1; BuiltInAdministratorEnabled = $false; CurrentUserIsAdmin = $true; Elevated = $true }
        ScreenLock = [pscustomobject]@{ InactivityTimeoutSeconds = $null; ScreenSaverActive = $false; ScreenSaverSecure = $false; ScreenSaverTimeoutSeconds = $null; SleepAcSeconds = 600; SleepDcSeconds = 300; SignInOnWakeAc = 1; SignInOnWakeDc = 1 }
    }
    foreach ($k in $Over.Keys) {
        $parts = $k -split '\.'
        $target = $f
        for ($i = 0; $i -lt $parts.Count - 1; $i++) { $target = $target.($parts[$i]) }
        $target.($parts[-1]) = $Over[$k]
    }
    return $f
}
function Get-Check($Results, $Id) { return @($Results | Where-Object { $_.Id -eq $Id })[0] }
function Invoke-Eval($Fact, $Policy) { return Get-PTCCCheckResultSet -Fact $Fact -Policy $Policy -Now $now }

Write-Host 'Policy and helpers' -ForegroundColor White
$p = Get-PTCCDefaultPolicy
Assert-That 'default policy min build 22000' ($p.MinimumOSBuild -eq 22000)
Assert-That 'bool parse yes' ((ConvertTo-PTCCBool -Value 'Yes' -SettingName x) -eq $true)
$threw = $false; try { ConvertTo-PTCCBool -Value 'maybe' -SettingName x } catch { $threw = $true }
Assert-That 'bool parse rejects maybe' $threw
$threw = $false; try { ConvertTo-PTCCNumber -Value '-1' -SettingName x } catch { $threw = $true }
Assert-That 'number rejects negative' $threw
Assert-That 'list split' ((Split-PTCCList -Text ' a ; b;;c ').Count -eq 3)
Assert-That 'list split empty' ((Split-PTCCList -Text '').Count -eq 0)
Assert-That 'name match contains' (Test-PTCCNameMatch -Name 'AnyDesk 9.0' -Pattern 'anydesk')
Assert-That 'name match wildcard' (Test-PTCCNameMatch -Name 'TeamViewer 15' -Pattern 'TeamViewer*')
Assert-That 'name match no false hit' (-not (Test-PTCCNameMatch -Name 'Microsoft Edge' -Pattern 'TeamViewer'))
$st = ConvertFrom-PTCCSecurityCenterState -ProductState 397568
Assert-That 'WSC state 397568 enabled+current' ($st.Enabled -and $st.UpToDate)
$st = ConvertFrom-PTCCSecurityCenterState -ProductState 393472
Assert-That 'WSC state 393472 disabled' (-not $st.Enabled)
$st = ConvertFrom-PTCCSecurityCenterState -ProductState 397584
Assert-That 'WSC state 397584 out of date' ($st.Enabled -and -not $st.UpToDate)
Assert-That 'release rank 25H2 > 24H2' ((ConvertTo-PTCCReleaseRank '25H2') -gt (ConvertTo-PTCCReleaseRank '24H2'))

Write-Host 'Baseline device' -ForegroundColor White
$r = Invoke-Eval (New-Fact) $p
Assert-That '15 checks' ($r.Count -eq 15)
Assert-That 'baseline overall Pass' ((Get-PTCCOverallResult -Results $r -TreatNotCheckedAsFail $false) -eq 'Pass') (($r | Where-Object { $_.Result -notin 'Pass','Info' } | ForEach-Object { "$($_.Id)=$($_.Result):$($_.Found)" }) -join ' | ')
Assert-That 'support 25H2 Pro pass' ((Get-Check $r 'OS.Support').Result -eq 'Pass')
Assert-That 'screen lock via sleep pass' ((Get-Check $r 'Device.ScreenLock').Result -eq 'Pass')
Assert-That 'EDR info when not required' ((Get-Check $r 'Security.EDR').Result -eq 'Info')

Write-Host 'Windows version and support' -ForegroundColor White
$r = Invoke-Eval (New-Fact @{ 'Os.DisplayVersion' = '24H2'; 'Os.Build' = 26100 }) $p
Assert-That '24H2 Pro ended 2026-10-13 -> Fail' ((Get-Check $r 'OS.Support').Result -eq 'Fail')
$r = Invoke-Eval (New-Fact @{ 'Os.DisplayVersion' = '24H2'; 'Os.Build' = 26100; 'Os.EditionId' = 'Enterprise' }) $p
Assert-That '24H2 Enterprise -> Pass' ((Get-Check $r 'OS.Support').Result -eq 'Pass')
$r = Invoke-Eval (New-Fact @{ 'Os.DisplayVersion' = '23H2'; 'Os.Build' = 22631; 'Os.EditionId' = 'Enterprise' }) $p
Assert-That '23H2 Enterprise ended 2026-11-10 -> Fail' ((Get-Check $r 'OS.Support').Result -eq 'Fail')
$r = Invoke-Eval (New-Fact @{ 'Os.DisplayVersion' = '26H2'; 'Os.Build' = 26300 }) $p
Assert-That 'newer release than table -> Pass' ((Get-Check $r 'OS.Support').Result -eq 'Pass')
$r = Invoke-Eval (New-Fact @{ 'Os.DisplayVersion' = '22H2'; 'Os.Build' = 19045; 'Os.Caption' = 'Microsoft Windows 10 Pro' }) $p
Assert-That 'Windows 10 -> version Fail' ((Get-Check $r 'OS.Version').Result -eq 'Fail')
Assert-That 'Windows 10 -> support Fail' ((Get-Check $r 'OS.Support').Result -eq 'Fail')
$p2 = Get-PTCCDefaultPolicy; $p2.AllowWindows10ESU = $true; $p2.MinimumOSBuild = 19045
$r = Invoke-Eval (New-Fact @{ 'Os.DisplayVersion' = '22H2'; 'Os.Build' = 19045 }) $p2
Assert-That 'Windows 10 with ESU allowed -> Warning' ((Get-Check $r 'OS.Support').Result -eq 'Warning')
Assert-That 'min build 19045 -> version Pass' ((Get-Check $r 'OS.Version').Result -eq 'Pass')
$r = Invoke-Eval (New-Fact @{ 'Os.DisplayVersion' = '24H2'; 'Os.Build' = 26100; 'Os.EditionId' = 'EnterpriseS' }) $p
Assert-That 'LTSC 2024 -> Pass' ((Get-Check $r 'OS.Support').Result -eq 'Pass')
$r = Invoke-Eval (New-Fact @{ 'Os.InstallationType' = 'Server' }) $p
Assert-That 'Server -> Warning' ((Get-Check $r 'OS.Support').Result -eq 'Warning')
$p3 = Get-PTCCDefaultPolicy
$p3.LifecycleOverrides['25H2'] = @{ Release = '25H2'; HomePro = [datetime]'2026-12-20'; Enterprise = [datetime]'2028-10-10' }
$r = Invoke-Eval (New-Fact) $p3
Assert-That 'override ending within 30 days -> Warning' ((Get-Check $r 'OS.Support').Result -eq 'Warning')
$r = Invoke-Eval (New-Fact @{ 'Os.Build' = 0 }) $p
Assert-That 'unreadable build -> NotChecked' ((Get-Check $r 'OS.Version').Result -eq 'NotChecked')

Write-Host 'Antivirus, signatures, EDR, tools, banned apps' -ForegroundColor White
$r = Invoke-Eval (New-Fact @{ 'Defender.SignatureLastUpdated' = $now.AddDays(-5) }) $p
Assert-That 'signatures 5 days -> Fail' ((Get-Check $r 'Security.Signatures').Result -eq 'Fail')
$third = @([pscustomobject]@{ Name = 'Windows Defender'; Enabled = $false; UpToDate = $true }, [pscustomobject]@{ Name = 'ESET Security'; Enabled = $true; UpToDate = $true })
$r = Invoke-Eval (New-Fact @{ 'Antivirus.Products' = $third; 'Defender.RunningMode' = 'Passive Mode'; 'Defender.RealTimeProtectionEnabled' = $false }) $p
Assert-That 'third-party AV -> Pass' ((Get-Check $r 'Security.Antivirus').Result -eq 'Pass')
Assert-That 'third-party up to date -> Pass' ((Get-Check $r 'Security.Signatures').Result -eq 'Pass')
$third[1].UpToDate = $false
$r = Invoke-Eval (New-Fact @{ 'Antivirus.Products' = $third; 'Defender.RunningMode' = 'Passive Mode'; 'Defender.RealTimeProtectionEnabled' = $false }) $p
Assert-That 'third-party out of date -> Fail' ((Get-Check $r 'Security.Signatures').Result -eq 'Fail')
$off = @([pscustomobject]@{ Name = 'Windows Defender'; Enabled = $false; UpToDate = $true })
$r = Invoke-Eval (New-Fact @{ 'Antivirus.Products' = $off; 'Defender.RealTimeProtectionEnabled' = $false }) $p
Assert-That 'no AV -> Fail' ((Get-Check $r 'Security.Antivirus').Result -eq 'Fail')
$p4 = Get-PTCCDefaultPolicy; $p4.RequireEDR = $true
$r = Invoke-Eval (New-Fact) $p4
Assert-That 'EDR required, none -> Fail' ((Get-Check $r 'Security.EDR').Result -eq 'Fail')
$r = Invoke-Eval (New-Fact @{ 'Edr.Found' = @('CrowdStrike Falcon') }) $p4
Assert-That 'EDR required, Falcon -> Pass' ((Get-Check $r 'Security.EDR').Result -eq 'Pass')
$p5 = Get-PTCCDefaultPolicy; $p5.RequiredSecurityTools = 'Defender|CrowdStrike; 7-Zip'
$r = Invoke-Eval (New-Fact) $p5
Assert-That 'required tools present -> Pass' ((Get-Check $r 'Security.RequiredTools').Result -eq 'Pass') (Get-Check $r 'Security.RequiredTools').Found
$p5.RequiredSecurityTools = 'Defender; Zscaler Client Connector'
$r = Invoke-Eval (New-Fact) $p5
$c = Get-Check $r 'Security.RequiredTools'
Assert-That 'required tool missing -> Fail naming it' ($c.Result -eq 'Fail' -and $c.Found -like '*Zscaler*')
$p6 = Get-PTCCDefaultPolicy; $p6.BannedApplications = 'AnyDesk; TeamViewer*; uTorrent'
$r = Invoke-Eval (New-Fact) $p6
Assert-That 'no banned apps -> Pass' ((Get-Check $r 'Apps.Banned').Result -eq 'Pass')
$r = Invoke-Eval (New-Fact @{ 'Apps.Names' = @('Microsoft Edge', 'AnyDesk', 'TeamViewer 15') }) $p6
$c = Get-Check $r 'Apps.Banned'
Assert-That 'banned apps found -> Fail lists only matches' ($c.Result -eq 'Fail' -and $c.Found -like '*AnyDesk*' -and $c.Found -notlike '*Edge*')
$r = Invoke-Eval (New-Fact @{ 'Apps.Read' = $false }) $p6
Assert-That 'apps unreadable -> NotChecked' ((Get-Check $r 'Apps.Banned').Result -eq 'NotChecked')

Write-Host 'Device protection' -ForegroundColor White
foreach ($case in @(@('Off', 'Fail'), @('Suspended', 'Fail'), @('Encrypting', 'Warning'), @('Unknown', 'NotChecked'))) {
    $r = Invoke-Eval (New-Fact @{ 'BitLocker.Status' = $case[0] }) $p
    Assert-That "BitLocker $($case[0]) -> $($case[1])" ((Get-Check $r 'Device.BitLocker').Result -eq $case[1])
}
$profiles = @([pscustomobject]@{ Name = 'Domain'; Enabled = $true }, [pscustomobject]@{ Name = 'Private'; Enabled = $true }, [pscustomobject]@{ Name = 'Public'; Enabled = $false })
$r = Invoke-Eval (New-Fact @{ 'Firewall.Profiles' = $profiles }) $p
$c = Get-Check $r 'Device.Firewall'
Assert-That 'firewall Public off -> Fail naming Public' ($c.Result -eq 'Fail' -and $c.Fix -like '*Public*')
$r = Invoke-Eval (New-Fact @{ 'Firewall.Profiles' = $profiles; 'Firewall.ThirdParty' = [pscustomobject]@{ Available = $true; Products = @([pscustomobject]@{ Name = 'Norton Smart Firewall'; Enabled = $true; UpToDate = $true }) } }) $p
Assert-That 'firewall off but third-party on -> Pass' ((Get-Check $r 'Device.Firewall').Result -eq 'Pass')
$r = Invoke-Eval (New-Fact @{ 'SecureBootTpm.SecureBoot' = $false; 'SecureBootTpm.Firmware' = 'Legacy BIOS' }) $p
Assert-That 'Secure Boot off -> Fail' ((Get-Check $r 'Device.SecureBoot').Result -eq 'Fail')
$r = Invoke-Eval (New-Fact @{ 'SecureBootTpm.TpmVersion' = '1.2' }) $p
Assert-That 'TPM 1.2 -> Fail' ((Get-Check $r 'Device.TPM').Result -eq 'Fail')
$r = Invoke-Eval (New-Fact @{ 'SecureBootTpm.TpmPresent' = $null }) $p
Assert-That 'TPM unreadable -> NotChecked' ((Get-Check $r 'Device.TPM').Result -eq 'NotChecked')
Write-Host 'TPM device list (standard user)' -ForegroundColor White
function New-Dev($Name, $Id, $Compat = @(), $Status = 'OK') { return [pscustomobject]@{ Name = $Name; DeviceID = $Id; CompatibleID = $Compat; HardwareID = @(); Status = $Status } }
$t = ConvertFrom-PTCCTpmDevice -Device @(New-Dev 'Trusted Platform Module 2.0' 'ACPI\STM0925\2&DABA3FF&0')
Assert-That 'STM vendor ID with 2.0 name -> 2.0 ready' ($t.Present -and $t.Version -eq '2.0' -and $t.Ready)
$t = ConvertFrom-PTCCTpmDevice -Device @(New-Dev 'Security device' 'ACPI\IFX0785\1' @('ACPI\MSFT0101'))
Assert-That 'Infineon via compatible ID MSFT0101 -> 2.0' ($t.Present -and $t.Version -eq '2.0')
$t = ConvertFrom-PTCCTpmDevice -Device @(New-Dev 'Trusted Platform Module 2.0' 'ACPI\MSFT0200\1')
Assert-That 'Pluton MSFT0200 -> 2.0' ($t.Present -and $t.Version -eq '2.0')
$t = ConvertFrom-PTCCTpmDevice -Device @(New-Dev 'Trusted Platform Module 2.0' 'ACPI\MSFT0101\1')
Assert-That 'classic MSFT0101 -> 2.0' ($t.Present -and $t.Version -eq '2.0')
$t = ConvertFrom-PTCCTpmDevice -Device @(New-Dev 'Trusted Platform Module 1.2' 'ACPI\PNP0C31\1')
Assert-That 'PNP0C31 -> 1.2' ($t.Present -and $t.Version -eq '1.2')
$t = ConvertFrom-PTCCTpmDevice -Device @(New-Dev 'Trusted Platform Module 2.0' 'ACPI\NTC0702\1' @() 'Error')
Assert-That 'TPM status Error -> not ready' ($t.Present -and -not $t.Ready)
$t = ConvertFrom-PTCCTpmDevice -Device @((New-Dev 'Trusted Platform Module 1.2' 'ACPI\PNP0C31\1'), (New-Dev 'Trusted Platform Module 2.0' 'ACPI\STM0925\1'))
Assert-That 'highest version wins' ($t.Version -eq '2.0')
$t = ConvertFrom-PTCCTpmDevice -Device @(New-Dev 'Microsoft Pluton Security Processor' 'ACPI\MSFT0200\X')
Assert-That 'non-TPM security device ignored' (-not $t.Present)
$t = ConvertFrom-PTCCTpmDevice -Device @()
Assert-That 'empty list -> not present' (-not $t.Present -and $null -eq $t.Version)
$t = ConvertFrom-PTCCTpmDevice -Device @(New-Dev 'Trusted Platform Module' 'ACPI\ABC0001\1')
Assert-That 'TPM name without version -> present, version unknown' ($t.Present -and $null -eq $t.Version)
$r = Invoke-Eval (New-Fact @{ 'SecureBootTpm.TpmVersion' = $null; 'SecureBootTpm.TpmMethod' = 'Standard user (device list)' }) $p
Assert-That 'TPM version unknown -> NotChecked' ((Get-Check $r 'Device.TPM').Result -eq 'NotChecked')
$r = Invoke-Eval (New-Fact @{ 'SecureBootTpm.TpmPresent' = $false; 'SecureBootTpm.TpmMethod' = 'Standard user (device list)' }) $p
$c = Get-Check $r 'Device.TPM'
Assert-That 'standard-user miss -> Fail with rerun-as-admin hint' ($c.Result -eq 'Fail' -and $c.Fix -like '*Run as administrator*')

Write-Host 'Updates, restart, admins, screen lock' -ForegroundColor White
$r = Invoke-Eval (New-Fact @{ 'Updates.LastQualityUpdate' = $now.AddDays(-50) }) $p
Assert-That 'update 50 days -> Fail' ((Get-Check $r 'OS.Updates').Result -eq 'Fail')
$r = Invoke-Eval (New-Fact @{ 'Updates.LastQualityUpdate' = $null; 'Updates.LastAnyUpdate' = $null }) $p
Assert-That 'no update date -> NotChecked' ((Get-Check $r 'OS.Updates').Result -eq 'NotChecked')
$r = Invoke-Eval (New-Fact @{ 'PendingReboot.Pending' = $true; 'PendingReboot.Reasons' = @('Windows Update') }) $p
Assert-That 'pending restart -> Warning' ((Get-Check $r 'OS.PendingRestart').Result -eq 'Warning')
$p7 = Get-PTCCDefaultPolicy; $p7.FailOnPendingReboot = $true; $p7.AllowUserLocalAdmin = $false; $p7.MaxLocalAdministrators = 1
$r = Invoke-Eval (New-Fact @{ 'PendingReboot.Pending' = $true; 'PendingReboot.Reasons' = @('Windows Update') }) $p7
Assert-That 'pending restart with FailOnPendingReboot -> Fail' ((Get-Check $r 'OS.PendingRestart').Result -eq 'Fail')
Assert-That 'user admin not allowed -> Fail' ((Get-Check $r 'Accounts.LocalAdmins').Result -eq 'Fail')
$r = Invoke-Eval (New-Fact @{ 'LocalAdmins.CurrentUserIsAdmin' = $false }) $p7
Assert-That 'standard user, 1 admin -> Pass' ((Get-Check $r 'Accounts.LocalAdmins').Result -eq 'Pass')
$r = Invoke-Eval (New-Fact @{ 'LocalAdmins.CurrentUserIsAdmin' = $false; 'LocalAdmins.CountedMembers' = 3 }) $p7
Assert-That '3 admins with max 1 -> Fail' ((Get-Check $r 'Accounts.LocalAdmins').Result -eq 'Fail')
$r = Invoke-Eval (New-Fact) $p
Assert-That 'admins Info when no limits' ((Get-Check $r 'Accounts.LocalAdmins').Result -eq 'Info')
$r = Invoke-Eval (New-Fact @{ 'ScreenLock.SleepAcSeconds' = 0 }) $p
Assert-That 'sleep never on AC -> Fail' ((Get-Check $r 'Device.ScreenLock').Result -eq 'Fail')
$r = Invoke-Eval (New-Fact @{ 'ScreenLock.SleepAcSeconds' = 0; 'ScreenLock.InactivityTimeoutSeconds' = 600 }) $p
Assert-That 'machine inactivity 10 min -> Pass' ((Get-Check $r 'Device.ScreenLock').Result -eq 'Pass')
$r = Invoke-Eval (New-Fact @{ 'ScreenLock.SleepAcSeconds' = 0; 'ScreenLock.ScreenSaverActive' = $true; 'ScreenLock.ScreenSaverSecure' = $false; 'ScreenLock.ScreenSaverTimeoutSeconds' = 300 }) $p
Assert-That 'screen saver without sign-in -> Fail' ((Get-Check $r 'Device.ScreenLock').Result -eq 'Fail')
$r = Invoke-Eval (New-Fact @{ 'ScreenLock.SleepAcSeconds' = 0; 'ScreenLock.ScreenSaverActive' = $true; 'ScreenLock.ScreenSaverSecure' = $true; 'ScreenLock.ScreenSaverTimeoutSeconds' = 300 }) $p
Assert-That 'secure screen saver 5 min -> Pass' ((Get-Check $r 'Device.ScreenLock').Result -eq 'Pass')
$r = Invoke-Eval (New-Fact @{ 'ScreenLock.SignInOnWakeDc' = 0 }) $p
Assert-That 'no sign-in on wake (battery) -> Fail' ((Get-Check $r 'Device.ScreenLock').Result -eq 'Fail')

Write-Host 'Overall result' -ForegroundColor White
$r = Invoke-Eval (New-Fact @{ 'BitLocker.Status' = 'Unknown' }) $p
Assert-That 'NotChecked -> Pass with warnings' ((Get-PTCCOverallResult -Results $r -TreatNotCheckedAsFail $false) -eq 'Pass with warnings')
Assert-That 'NotChecked + TreatNotCheckedAsFail -> Fail' ((Get-PTCCOverallResult -Results $r -TreatNotCheckedAsFail $true) -eq 'Fail')

Write-Host 'Policy files (CSV, XLSX, errors)' -ForegroundColor White
$tmp = Join-Path ([IO.Path]::GetTempPath()) ('ptcc-test-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $tmp)
$csvPath = Join-Path $tmp 'policy.csv'
@'
Setting,Value
# comment row,ignored
ProjectName,Contoso Migration
ProjectCode,PRJ-01
RequireEDR,true
MaxSignatureAgeDays,2
BannedApplications,AnyDesk;TeamViewer*
Lifecycle.25H2,HomePro=2027-10-12;Enterprise=2028-10-10
UnknownThing,1
'@ | Set-Content -LiteralPath $csvPath -Encoding UTF8
$loaded = Import-PTCCPolicy -Path $csvPath -WarningAction SilentlyContinue
Assert-That 'CSV ProjectCode read' ($loaded.Policy.ProjectCode -eq 'PRJ-01')
Assert-That 'CSV bool read' ($loaded.Policy.RequireEDR -eq $true)
Assert-That 'CSV number read' ($loaded.Policy.MaxSignatureAgeDays -eq 2)
Assert-That 'CSV lifecycle override read' ($loaded.Policy.LifecycleOverrides.ContainsKey('25H2'))
Assert-That 'CSV unknown setting warned' (@($loaded.Info.Warnings | Where-Object { $_ -like '*UnknownThing*' }).Count -eq 1)
Assert-That 'CSV policy hash recorded' ($loaded.Info.FileHash.Length -eq 64)
$hasPython = $null -ne (Get-Command python3 -ErrorAction SilentlyContinue)
if ($hasPython) { & python3 -c 'import openpyxl' 2>$null; $hasPython = ($LASTEXITCODE -eq 0) }
if ($hasPython) {
    $xlsxPath = Join-Path $tmp 'policy.xlsx'
    $py = @"
import openpyxl
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Policy'
ws.append(['Protecon partner device policy'])
ws.append(['Setting','Value'])
ws.append(['ProjectName','Fabrikam Rollout'])
ws.append(['RequireBitLocker', False])
ws.append(['MaxScreenLockMinutes', 10])
ws.append(['RequiredSecurityTools','Defender|CrowdStrike'])
wb.save(r'$xlsxPath')
"@
    $py | python3 -
    $loaded = Import-PTCCPolicy -Path $xlsxPath
    Assert-That 'XLSX title row skipped, ProjectName read' ($loaded.Policy.ProjectName -eq 'Fabrikam Rollout')
    Assert-That 'XLSX boolean cell read' ($loaded.Policy.RequireBitLocker -eq $false)
    Assert-That 'XLSX number cell read' ($loaded.Policy.MaxScreenLockMinutes -eq 10)
    Assert-That 'XLSX text read' ($loaded.Policy.RequiredSecurityTools -eq 'Defender|CrowdStrike')
}
else { Write-Host '  SKIP XLSX tests (python3 with openpyxl not found)' -ForegroundColor Yellow }
$badPath = Join-Path $tmp 'bad.csv'
"Setting,Value`nRequireTPM,sometimes" | Set-Content -LiteralPath $badPath
$threw = $false; try { Import-PTCCPolicy -Path $badPath } catch { $threw = $true }
Assert-That 'bad bool in policy -> error' $threw
"Name,Data`nx,y" | Set-Content -LiteralPath $badPath
$threw = $false; try { Import-PTCCPolicy -Path $badPath } catch { $threw = $true }
Assert-That 'wrong CSV columns -> error' $threw
"Setting,Value`nLifecycle.25H2,HomePro=2027-13-01;Enterprise=2028-10-10" | Set-Content -LiteralPath $badPath
$threw = $false; try { Import-PTCCPolicy -Path $badPath } catch { $threw = $true }
Assert-That 'bad lifecycle date -> error' $threw

Write-Host 'End-to-end run (mocked device)' -ForegroundColor White
function Test-PTCCIsWindows { return $true }
$script:mockFact = New-Fact @{ 'Apps.Names' = @('Microsoft Edge', 'AnyDesk') }
function Get-PTCCDeviceFact { return $script:mockFact }
$out = Join-Path $tmp 'out'
[void](New-Item -ItemType Directory -Path $out)
$code = Invoke-PTCCMain -PolicyPath $csvPath -OutputPath $out -PartnerOrganization 'Partner <Org> & Co' -PartnerName 'Ana Muñoz' -PartnerEmail 'ana@example.com' -AcceptConsent -Now $now -WarningAction SilentlyContinue
Assert-That 'exit 1 (Fail: EDR required + AnyDesk banned)' ($code -eq 1) "code=$code"
$runDir = @(Get-ChildItem -LiteralPath $out -Directory)[0]
$files = @(Get-ChildItem -LiteralPath $runDir.FullName -File | ForEach-Object { $_.Extension })
Assert-That 'html, json, zip, sha256 written' (($files -contains '.html') -and ($files -contains '.json') -and ($files -contains '.zip') -and ($files -contains '.txt'))
Assert-That 'folder name has code, device, timestamp' ($runDir.Name -eq 'PTCC-PartnerDeviceReport_PRJ-01_PARTNER-LT01_20261208-140000')
$json = Get-Content -LiteralPath (Get-ChildItem $runDir.FullName -Filter *.json).FullName -Raw -Encoding UTF8 | ConvertFrom-Json
Assert-That 'JSON overall Fail' ($json.Overall -eq 'Fail')
Assert-That 'JSON partner name UTF-8 intact' ($json.Partner.Name -eq 'Ana Muñoz')
Assert-That 'JSON 15 checks' (@($json.Checks).Count -eq 15)
Assert-That 'JSON has policy hash' ($json.Project.PolicyHash.Length -eq 64)
Assert-That 'JSON consent recorded' ($json.Consent.Accepted -and $json.Consent.Method -eq 'Parameter')
$rawJson = Get-Content -LiteralPath (Get-ChildItem $runDir.FullName -Filter *.json).FullName -Raw
Assert-That 'JSON has no full app list (Edge not present)' ($rawJson -notlike '*Microsoft Edge*')
$html = Get-Content -LiteralPath (Get-ChildItem $runDir.FullName -Filter *.html).FullName -Raw -Encoding UTF8
Assert-That 'HTML escapes partner org' ($html -like '*Partner &lt;Org&gt; &amp; Co*' -and $html -notlike '*Partner <Org>*')
Assert-That 'HTML brand red present' ($html -like '*#c63527*')
Assert-That 'HTML does not name the script' ($html -notlike '*Get-PTCCPartnerDeviceReport*')
Assert-That 'HTML has contact email' ($html -like '*sidney.robin@protecontech.com*')
$zip = (Get-ChildItem $runDir.FullName -Filter *.zip).FullName
$hashLine = (Get-Content -LiteralPath (Get-ChildItem $runDir.FullName -Filter *.txt).FullName)[1]
Assert-That 'hash file zip line matches zip' ($hashLine.StartsWith((Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash))
$fileBytes = [IO.File]::ReadAllBytes((Get-ChildItem $runDir.FullName -Filter *.json).FullName)
Assert-That 'JSON written without BOM' (-not ($fileBytes[0] -eq 0xEF -and $fileBytes[1] -eq 0xBB))

Write-Host 'Second run same second -> new folder; pass case exit 0' -ForegroundColor White
$script:mockFact = New-Fact
$code = Invoke-PTCCMain -OutputPath $out -PartnerOrganization 'Org' -PartnerName 'Name' -PartnerEmail '' -AcceptConsent -Now $now
Assert-That 'default policy, clean device -> exit 0' ($code -eq 0) "code=$code"
Assert-That 'no folder collision' (@(Get-ChildItem -LiteralPath $out -Directory).Count -eq 2)

Write-Host 'Input errors' -ForegroundColor White
$code = Invoke-PTCCMain -PolicyPath (Join-Path $tmp 'missing.csv') -OutputPath $out -PartnerOrganization 'O' -PartnerName 'N' -AcceptConsent -Now $now
Assert-That 'missing policy -> exit 2' ($code -eq 2)
$code = Invoke-PTCCMain -OutputPath (Join-Path $tmp 'nope') -PartnerOrganization 'O' -PartnerName 'N' -AcceptConsent -Now $now
Assert-That 'missing output folder -> exit 2' ($code -eq 2)
$code = Invoke-PTCCMain -OutputPath $out -PartnerOrganization 'O' -PartnerName 'N' -PartnerEmail 'not-an-email' -AcceptConsent -Now $now
Assert-That 'bad email -> exit 2' ($code -eq 2)
$before = @(Get-ChildItem -LiteralPath $out -Directory).Count
function Request-PTCCConsent { return [pscustomobject]@{ Accepted = $false; Method = 'Prompt'; AcceptedUtc = $null } }
$code = Invoke-PTCCMain -OutputPath $out -PartnerOrganization 'O' -PartnerName 'N' -Now $now
Assert-That 'consent declined -> exit 3' ($code -eq 3)
Assert-That 'consent declined -> nothing written' (@(Get-ChildItem -LiteralPath $out -Directory).Count -eq $before)
function Test-PTCCIsWindows { return $false }
$code = Invoke-PTCCMain -OutputPath $out -PartnerOrganization 'O' -PartnerName 'N' -AcceptConsent -Now $now
Assert-That 'not Windows -> exit 4' ($code -eq 4)

Write-Host 'Verify mode' -ForegroundColor White
$zipHash = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash
$code = Invoke-PTCCMain -VerifyPackage $zip -ExpectedHash $zipHash.ToLowerInvariant()
Assert-That 'verify matching hash (lower case) -> 0' ($code -eq 0)
$code = Invoke-PTCCMain -VerifyPackage $zip -ExpectedHash ('0' * 64)
Assert-That 'verify wrong hash -> 5' ($code -eq 5)
$code = Invoke-PTCCMain -VerifyPackage (Join-Path $tmp 'nothing.zip')
Assert-That 'verify missing file -> 5' ($code -eq 5)
$code = Invoke-PTCCMain -Version
Assert-That '-Version -> 0' ($code -eq 0)

Remove-Item -LiteralPath $tmp -Recurse -Force
Write-Host ''
Write-Host "Result: $script:pass passed, $script:fail failed" -ForegroundColor White
if ($script:fail -gt 0) { exit 1 }
