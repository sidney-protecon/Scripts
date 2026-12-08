<#
.SYNOPSIS
    Monitors installed applications and processes and sends an email alert (Microsoft Graph)
    when applications are installed, removed or updated, or monitored processes start or stop.

.DESCRIPTION
    Each run compares the installed applications (64-bit and 32-bit uninstall registry keys) and
    the running processes with the state saved by the last run (-StateFile), sends one HTML
    report through Microsoft Graph sendMail when anything changed, then saves the new state.

    No credentials are kept in this script. Sign-in settings come from a settings file (CSV, or
    XLSX when the ImportExcel module is installed) with two columns, Setting and Value, and can
    be overridden on the command line:

        Setting,Value
        TenantId,<directory (tenant) ID>
        ClientId,<application (client) ID>
        Sender,<mailbox the app sends as>
        Recipient,<address>;<address>
        CertificateThumbprint,<thumbprint>          (recommended; certificate in Cert:\LocalMachine\My or Cert:\CurrentUser\My)
        ClientSecret,dpapi-machine:<protected>      (only if no certificate; written by -ProtectSecret)

    Secrets are never read as plain text: a ClientSecret value must be a DPAPI-protected value
    written by -ProtectSecret (dpapi-user: readable only by the same Windows user on the same
    computer; dpapi-machine: readable only on the same computer, needed when the scheduled task
    runs as SYSTEM). A plain-text secret in the file stops the run. Without a certificate or a
    protected secret, an interactive run asks for the secret (input hidden); a non-interactive
    run stops.

    Runs in Windows PowerShell 5.1 (the scheduled task uses powershell.exe) and PowerShell 7.

.PARAMETER AppName
    Name of a single application to monitor. If omitted, all applications are monitored.

.PARAMETER StateFile
    JSON file holding the last known state. Default: state.json next to the script.

.PARAMETER SettingsPath
    Settings file (CSV, or XLSX with ImportExcel). Default: AppMonitor.settings.csv next to the
    script. Keep it out of the Scripts repo (.gitignore blocks *.settings.csv and *.settings.xlsx).

.PARAMETER TenantId
    Overrides the TenantId setting.

.PARAMETER ClientId
    Overrides the ClientId setting.

.PARAMETER SenderAddress
    Overrides the Sender setting (mailbox used for sendMail). Named SenderAddress because
    $Sender is a PowerShell automatic variable.

.PARAMETER Recipient
    Overrides the Recipient setting. One or more addresses.

.PARAMETER CertificateThumbprint
    Overrides the CertificateThumbprint setting. Certificate sign-in is used when a thumbprint
    is set (from here or the settings file).

.PARAMETER ClientSecret
    Client secret as a SecureString (for example from Read-Host -AsSecureString). Overrides the
    ClientSecret setting. Ignored when a certificate thumbprint is set.

.PARAMETER ProtectSecret
    Asks for the client secret (input hidden), protects it with DPAPI (-SecretScope) and writes
    it to the ClientSecret row of a CSV settings file. For an XLSX file the protected value is
    shown so it can be pasted into the Value cell. Nothing is monitored or sent in this mode.

.PARAMETER SecretScope
    DPAPI scope for -ProtectSecret: CurrentUser (default) or LocalMachine. Use LocalMachine for a
    scheduled task that runs as SYSTEM.

.EXAMPLE
    .\AppMonitor.ps1 -ProtectSecret -SecretScope LocalMachine
    Stores the client secret in AppMonitor.settings.csv, protected for this computer.

.EXAMPLE
    .\AppMonitor.ps1 -SettingsPath .\AppMonitor.settings.csv
    One monitoring run with the settings file (certificate or protected secret).

.EXAMPLE
    .\AppMonitor.ps1 -ClientSecret (Read-Host 'Client secret' -AsSecureString)
    One run with the secret typed at the prompt (not saved).

.NOTES
    Version:   1.1.1
    Author:    Sidney Robin, ProteconCorp, LLC; assisted by ProteconCorp, LLC's commercially
               containerized AI
    Copyright: (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence:   Proprietary to ProteconCorp, LLC. Not for distribution without written
               authorization from ProteconCorp, LLC.

    Changelog:
    1.1.1  2026-12-08  -Sender parameter renamed -SenderAddress (PSScriptAnalyzer
                       PSAvoidAssignmentToAutomaticVariable: $Sender is automatic); the
                       settings file row is still Sender.
    1.1.0  2026-12-08  Hard-coded tenant ID, app ID, client secret and mail addresses removed.
                       Settings file (CSV/XLSX, Setting/Value) with command-line overrides;
                       certificate sign-in (client assertion) or a DPAPI-protected client secret;
                       -ProtectSecret/-SecretScope to store the secret; hidden prompt when
                       interactive; plain-text secrets refused. Token requested directly from
                       the Microsoft identity platform (MSAL.PS no longer needed). Unused SMTP
                       parameters (SmtpServer, SmtpPort, From, To, Credential, UseSsl) removed;
                       Sender/Recipient replace From/To. Report arrow made ASCII for 5.1;
                       report text HTML-encoded. Get-InstalledApps/Get-ProcessStates renamed
                       Get-InstalledApp/Get-ProcessState (singular nouns).
    1.0.0  2025-06-26  First version (Graph sendMail with an embedded client secret).
#>

[CmdletBinding(DefaultParameterSetName = 'Monitor')]
param(
    [Parameter(ParameterSetName = 'Monitor')]
    [string]$AppName,

    [Parameter(ParameterSetName = 'Monitor')]
    [string]$StateFile = (Join-Path $PSScriptRoot 'state.json'),

    [string]$SettingsPath = (Join-Path $PSScriptRoot 'AppMonitor.settings.csv'),

    [Parameter(ParameterSetName = 'Monitor')]
    [string]$TenantId,

    [Parameter(ParameterSetName = 'Monitor')]
    [string]$ClientId,

    [Parameter(ParameterSetName = 'Monitor')]
    [string]$SenderAddress,

    [Parameter(ParameterSetName = 'Monitor')]
    [string[]]$Recipient,

    [Parameter(ParameterSetName = 'Monitor')]
    [string]$CertificateThumbprint,

    [Parameter(ParameterSetName = 'Monitor')]
    [securestring]$ClientSecret,

    [Parameter(Mandatory, ParameterSetName = 'Protect')]
    [switch]$ProtectSecret,

    [Parameter(ParameterSetName = 'Protect')]
    [ValidateSet('CurrentUser', 'LocalMachine')]
    [string]$SecretScope = 'CurrentUser'
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$ScriptVersion = '1.1.1'
$DpapiEntropy  = [System.Text.Encoding]::UTF8.GetBytes('PTCC.AppMonitor.ClientSecret')

# ---------------------------------------------------------------------------------------------
# Settings and secrets
# ---------------------------------------------------------------------------------------------

# Reads a Setting/Value file (CSV, or XLSX with ImportExcel) into a hashtable. Missing file = empty.
function Read-PTCCSettingsFile {
    param([Parameter(Mandatory)][string]$Path)

    $settings = @{}
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $settings }

    $extension = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()
    if ($extension -eq '.csv') {
        $rows = @(Import-Csv -LiteralPath $Path)
    }
    elseif ($extension -eq '.xlsx') {
        if (-not (Get-Command -Name Import-Excel -ErrorAction SilentlyContinue)) {
            throw "Settings file '$Path' is XLSX but the ImportExcel module is not installed. Install it (Install-Module ImportExcel -Scope CurrentUser) or save the settings as CSV."
        }
        $rows = @(Import-Excel -Path $Path)
    }
    else {
        throw "Settings file '$Path' must be .csv or .xlsx."
    }

    if ($rows.Count -gt 0) {
        $columns = @($rows[0].PSObject.Properties.Name)
        if (($columns -notcontains 'Setting') -or ($columns -notcontains 'Value')) {
            throw "Settings file '$Path' needs the columns Setting and Value."
        }
    }
    foreach ($row in $rows) {
        $name = [string]$row.Setting
        if ([string]::IsNullOrWhiteSpace($name)) { continue }
        $settings[$name.Trim()] = ([string]$row.Value).Trim()
    }
    return $settings
}

function Initialize-PTCCDpapi {
    if (-not ('System.Security.Cryptography.ProtectedData' -as [type])) {
        Add-Type -AssemblyName System.Security -ErrorAction SilentlyContinue
    }
    if (-not ('System.Security.Cryptography.ProtectedData' -as [type])) {
        throw 'DPAPI (System.Security.Cryptography.ProtectedData) is not available. Protected secrets need Windows.'
    }
}

# Protects a secret with DPAPI and returns 'dpapi-user:<base64>' or 'dpapi-machine:<base64>'.
function Protect-PTCCSecret {
    param(
        [Parameter(Mandatory)][securestring]$Secret,
        [Parameter(Mandatory)][ValidateSet('CurrentUser', 'LocalMachine')][string]$Scope
    )
    Initialize-PTCCDpapi
    $plainBytes = $null
    $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($Secret)
    try {
        $plainBytes = [System.Text.Encoding]::UTF8.GetBytes([Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr))
        $dpapiScope = [System.Security.Cryptography.DataProtectionScope]::$Scope
        $protected  = [System.Security.Cryptography.ProtectedData]::Protect($plainBytes, $DpapiEntropy, $dpapiScope)
    }
    finally {
        [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
        if ($plainBytes) { [Array]::Clear($plainBytes, 0, $plainBytes.Length) }
    }
    $prefix = 'dpapi-user'
    if ($Scope -eq 'LocalMachine') { $prefix = 'dpapi-machine' }
    return ('{0}:{1}' -f $prefix, [Convert]::ToBase64String($protected))
}

# Turns a stored 'dpapi-user:'/'dpapi-machine:' value back into a SecureString. Plain text is refused.
function Unprotect-PTCCSecret {
    param(
        [Parameter(Mandatory)][string]$StoredValue,
        [Parameter(Mandatory)][string]$SettingName
    )
    if ($StoredValue -notmatch '^dpapi-(user|machine):(?<data>[A-Za-z0-9+/=]+)$') {
        throw "The $SettingName value in the settings file is not a protected value. Plain-text secrets are not accepted: clear the cell, then run with -ProtectSecret to store it protected."
    }
    $data = $Matches['data']
    Initialize-PTCCDpapi
    $plainBytes = $null
    try {
        $scope = [System.Security.Cryptography.DataProtectionScope]::CurrentUser
        if ($StoredValue.StartsWith('dpapi-machine:')) { $scope = [System.Security.Cryptography.DataProtectionScope]::LocalMachine }
        $plainBytes = [System.Security.Cryptography.ProtectedData]::Unprotect([Convert]::FromBase64String($data), $DpapiEntropy, $scope)
        $secure = New-Object System.Security.SecureString
        foreach ($ch in [System.Text.Encoding]::UTF8.GetChars($plainBytes)) { $secure.AppendChar($ch) }
        $secure.MakeReadOnly()
        return $secure
    }
    catch [System.Security.Cryptography.CryptographicException] {
        throw "The $SettingName value cannot be unprotected by this account on this computer (DPAPI). Run -ProtectSecret again as the account that runs the monitor (use -SecretScope LocalMachine for a SYSTEM task)."
    }
    finally {
        if ($plainBytes) { [Array]::Clear($plainBytes, 0, $plainBytes.Length) }
    }
}

# Writes or replaces one Setting row in a CSV settings file (atomic replace).
function Write-PTCCSettingsFileValue {
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$Setting,
        [Parameter(Mandatory)][string]$Value
    )
    $rows = New-Object System.Collections.Generic.List[object]
    if (Test-Path -LiteralPath $Path -PathType Leaf) {
        foreach ($row in @(Import-Csv -LiteralPath $Path)) {
            if ([string]$row.Setting -ne $Setting) { $rows.Add([pscustomobject]@{ Setting = [string]$row.Setting; Value = [string]$row.Value }) }
        }
    }
    $rows.Add([pscustomobject]@{ Setting = $Setting; Value = $Value })
    $fullPath = [System.IO.Path]::GetFullPath($Path)
    $folder = Split-Path -Parent $fullPath
    if (-not (Test-Path -LiteralPath $folder)) { $null = New-Item -ItemType Directory -Path $folder -Force }
    $temp = Join-Path $folder ('.{0}.{1}.tmp' -f [System.IO.Path]::GetFileName($fullPath), [guid]::NewGuid().ToString('N'))
    $rows | ConvertTo-Csv -NoTypeInformation | Set-Content -LiteralPath $temp -Encoding UTF8
    Move-Item -LiteralPath $temp -Destination $fullPath -Force
}

function ConvertTo-PlainText {
    param([Parameter(Mandatory)][securestring]$Secure)
    $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($Secure)
    try { return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr) }
    finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
}

function ConvertTo-Base64Url {
    param([Parameter(Mandatory)][byte[]]$Bytes)
    return [Convert]::ToBase64String($Bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_')
}

function Get-PTCCCertificate {
    param([Parameter(Mandatory)][string]$Thumbprint)
    $clean = ($Thumbprint -replace '[^0-9A-Fa-f]', '').ToUpperInvariant()
    foreach ($store in 'Cert:\LocalMachine\My', 'Cert:\CurrentUser\My') {
        $cert = Get-ChildItem -Path $store -ErrorAction SilentlyContinue | Where-Object { $_.Thumbprint -eq $clean } | Select-Object -First 1
        if ($cert) {
            if (-not $cert.HasPrivateKey) { throw "Certificate $clean in $store has no private key this account can use." }
            return $cert
        }
    }
    throw "Certificate $clean not found in Cert:\LocalMachine\My or Cert:\CurrentUser\My."
}

# Signed JWT client assertion (RS256) for certificate sign-in.
function Get-PTCCClientAssertion {
    param(
        [Parameter(Mandatory)][System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate,
        [Parameter(Mandatory)][string]$Tenant,
        [Parameter(Mandatory)][string]$AppId
    )
    $now    = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
    $header = [ordered]@{ alg = 'RS256'; typ = 'JWT'; x5t = (ConvertTo-Base64Url -Bytes $Certificate.GetCertHash()) }
    $claims = [ordered]@{
        aud = "https://login.microsoftonline.com/$Tenant/oauth2/v2.0/token"
        iss = $AppId
        sub = $AppId
        jti = [guid]::NewGuid().ToString()
        nbf = $now - 60
        exp = $now + 600
    }
    $encodedHeader = ConvertTo-Base64Url -Bytes ([System.Text.Encoding]::UTF8.GetBytes(($header | ConvertTo-Json -Compress)))
    $encodedClaims = ConvertTo-Base64Url -Bytes ([System.Text.Encoding]::UTF8.GetBytes(($claims | ConvertTo-Json -Compress)))
    $unsigned = "$encodedHeader.$encodedClaims"
    $rsa = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($Certificate)
    if (-not $rsa) { throw 'The certificate private key is not an RSA key.' }
    $signature = $rsa.SignData([System.Text.Encoding]::UTF8.GetBytes($unsigned),
        [System.Security.Cryptography.HashAlgorithmName]::SHA256,
        [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
    return "$unsigned.$(ConvertTo-Base64Url -Bytes $signature)"
}

# App-only Graph token: certificate when a thumbprint is set, otherwise the client secret.
function Get-PTCCGraphToken {
    param(
        [Parameter(Mandatory)][string]$Tenant,
        [Parameter(Mandatory)][string]$AppId,
        [string]$Thumbprint,
        [securestring]$Secret
    )
    $body = @{
        client_id  = $AppId
        scope      = 'https://graph.microsoft.com/.default'
        grant_type = 'client_credentials'
    }
    if ($Thumbprint) {
        $cert = Get-PTCCCertificate -Thumbprint $Thumbprint
        $body.client_assertion_type = 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer'
        $body.client_assertion      = Get-PTCCClientAssertion -Certificate $cert -Tenant $Tenant -AppId $AppId
    }
    elseif ($Secret) {
        $body.client_secret = ConvertTo-PlainText -Secure $Secret
    }
    else {
        throw 'No certificate thumbprint or client secret available.'
    }
    try {
        $response = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$Tenant/oauth2/v2.0/token" -Body $body -ContentType 'application/x-www-form-urlencoded'
    }
    finally {
        $body.Remove('client_secret')
        $body.Remove('client_assertion')
    }
    return $response.access_token
}

# Resolves the run settings: command line first, then the settings file. Stops on anything missing.
function Resolve-PTCCRunSetting {
    param([Parameter(Mandatory)][hashtable]$FileSettings, [Parameter(Mandatory)][hashtable]$Bound)

    $resolved = @{}
    $parameterFor = @{ TenantId = 'TenantId'; ClientId = 'ClientId'; Sender = 'SenderAddress'; CertificateThumbprint = 'CertificateThumbprint' }
    foreach ($name in 'TenantId', 'ClientId', 'Sender', 'CertificateThumbprint') {
        $value = $null
        $parameterName = $parameterFor[$name]
        if ($Bound.ContainsKey($parameterName) -and $Bound[$parameterName]) { $value = [string]$Bound[$parameterName] }
        elseif ($FileSettings.ContainsKey($name) -and $FileSettings[$name]) { $value = $FileSettings[$name] }
        $resolved[$name] = $value
    }

    $recipients = @()
    if ($Bound.ContainsKey('Recipient') -and $Bound['Recipient']) { $recipients = @($Bound['Recipient']) }
    elseif ($FileSettings.ContainsKey('Recipient') -and $FileSettings['Recipient']) { $recipients = @($FileSettings['Recipient']) }
    $resolved['Recipient'] = @($recipients | ForEach-Object { $_ -split '[;,]' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })

    $missing = @()
    foreach ($name in 'TenantId', 'ClientId', 'Sender') { if (-not $resolved[$name]) { $missing += $name } }
    if ($resolved['Recipient'].Count -eq 0) { $missing += 'Recipient' }
    if ($missing.Count -gt 0) {
        $missingParameters = @($missing | ForEach-Object { if ($_ -eq 'Sender') { 'SenderAddress' } else { $_ } })
        throw ("Missing setting(s): {0}. Set them in the settings file ({1}) or pass -{2}." -f ($missing -join ', '), $SettingsPath, ($missingParameters -join ', -'))
    }

    $resolved['ClientSecret'] = $null
    if (-not $resolved['CertificateThumbprint']) {
        if ($Bound.ContainsKey('ClientSecret') -and $Bound['ClientSecret']) {
            $resolved['ClientSecret'] = $Bound['ClientSecret']
        }
        elseif ($FileSettings.ContainsKey('ClientSecret') -and $FileSettings['ClientSecret']) {
            $resolved['ClientSecret'] = Unprotect-PTCCSecret -StoredValue $FileSettings['ClientSecret'] -SettingName 'ClientSecret'
        }
        elseif (Test-PTCCInteractive) {
            $resolved['ClientSecret'] = Read-Host -Prompt 'Client secret (input hidden, not saved)' -AsSecureString
            if ($resolved['ClientSecret'].Length -eq 0) { throw 'No client secret entered.' }
        }
        else {
            throw 'No certificate thumbprint or protected client secret in the settings file, and this run cannot prompt (non-interactive). Run -ProtectSecret -SecretScope LocalMachine, or set CertificateThumbprint.'
        }
    }
    return $resolved
}

function Test-PTCCInteractive {
    if (-not [Environment]::UserInteractive) { return $false }
    if ($Host.Name -eq 'Default Host') { return $false }
    $nonInteractive = [Environment]::GetCommandLineArgs() | Where-Object { $_ -match '^-NonI' }
    return (-not $nonInteractive)
}

# ---------------------------------------------------------------------------------------------
# Monitoring
# ---------------------------------------------------------------------------------------------

# Installed applications (64-bit + 32-bit uninstall keys), filtered by -AppName when given.
function Get-InstalledApp {
    $apps = @()
    $paths = @(
        'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*',
        'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
    )
    foreach ($path in $paths) {
        foreach ($key in Get-ItemProperty $path -ErrorAction SilentlyContinue) {
            if ($key.PSObject.Properties['DisplayName'] -and $key.DisplayName) {
                $version = $null
                if ($key.PSObject.Properties['DisplayVersion']) { $version = $key.DisplayVersion }
                $apps += [pscustomobject]@{ Name = $key.DisplayName; Version = $version }
            }
        }
    }
    if ($AppName) { $apps = $apps | Where-Object { $_.Name -eq $AppName } }
    return @($apps | Sort-Object Name)
}

# Running process names, filtered by the first word of -AppName when given.
function Get-ProcessState {
    $procList = Get-Process | Select-Object -ExpandProperty ProcessName -Unique
    if ($AppName) {
        $baseName = $AppName.Split()[0]
        $procList = $procList | Where-Object { $_ -like "*$baseName*" }
    }
    return @($procList | ForEach-Object { [pscustomobject]@{ Name = $_; IsRunning = $true } })
}

function Get-State {
    if (Test-Path -LiteralPath $StateFile) { return Get-Content -LiteralPath $StateFile -Raw | ConvertFrom-Json }
    return [pscustomobject]@{ Apps = @(); Processes = @() }
}

function Save-State {
    param($State)
    $State | ConvertTo-Json -Depth 4 | Out-File -LiteralPath $StateFile -Encoding UTF8
}

function Compare-State {
    param($Old, $New)

    $changes = [pscustomobject]@{ Updated = @(); Removed = @(); Installed = @(); Stopped = @(); Started = @() }
    $oldApps = @($Old.Apps | Where-Object { $null -ne $_ })
    $newApps = @($New.Apps | Where-Object { $null -ne $_ })
    $oldNames = @($oldApps | ForEach-Object { $_.Name })
    $newNames = @($newApps | ForEach-Object { $_.Name })

    $changes.Removed   = @($oldApps | Where-Object { $newNames -notcontains $_.Name })
    $changes.Installed = @($newApps | Where-Object { $oldNames -notcontains $_.Name })
    foreach ($n in $newApps) {
        $o = $oldApps | Where-Object { $_.Name -eq $n.Name } | Select-Object -First 1
        if ($o -and $n.Version -ne $o.Version) {
            $changes.Updated += [pscustomobject]@{ Name = $n.Name; OldVer = $o.Version; NewVer = $n.Version }
        }
    }

    $oldProcs = @($Old.Processes | Where-Object { $null -ne $_ })
    $newProcs = @($New.Processes | Where-Object { $null -ne $_ })
    $oldP = @($oldProcs | ForEach-Object { $_.Name })
    $newP = @($newProcs | ForEach-Object { $_.Name })
    $changes.Stopped = @($oldProcs | Where-Object { $newP -notcontains $_.Name })
    $changes.Started = @($newProcs | Where-Object { $oldP -notcontains $_.Name })
    return $changes
}

function Get-ChangeCount {
    param($Changes)
    return @($Changes.Updated).Count + @($Changes.Removed).Count + @($Changes.Installed).Count + @($Changes.Stopped).Count + @($Changes.Started).Count
}

function ConvertTo-ReportHtml {
    param($Changes)
    $enc = { param($text) [System.Net.WebUtility]::HtmlEncode([string]$text) }
    $body = "<h2>App Monitoring Report - $(& $enc $env:COMPUTERNAME) - $(Get-Date)</h2>"
    foreach ($cat in 'Updated', 'Installed', 'Removed', 'Stopped', 'Started') {
        $list = @($Changes.$cat)
        if ($list.Count -eq 0) { continue }
        $body += "<h3>$cat</h3><ul>"
        foreach ($item in $list) {
            switch ($cat) {
                'Updated'   { $body += "<li>$(& $enc $item.Name): $(& $enc $item.OldVer) -&gt; $(& $enc $item.NewVer)</li>" }
                'Installed' { $body += "<li>$(& $enc $item.Name) v$(& $enc $item.Version)</li>" }
                'Removed'   { $body += "<li>$(& $enc $item.Name) v$(& $enc $item.Version)</li>" }
                default     { $body += "<li>$(& $enc $item.Name)</li>" }
            }
        }
        $body += '</ul>'
    }
    return $body
}

function Send-Notification {
    param($Changes, [Parameter(Mandatory)][hashtable]$Run)

    if ((Get-ChangeCount -Changes $Changes) -eq 0) { return }

    $token = Get-PTCCGraphToken -Tenant $Run.TenantId -AppId $Run.ClientId -Thumbprint $Run.CertificateThumbprint -Secret $Run.ClientSecret
    $mail = @{
        message         = @{
            subject      = "App Monitor Alert: Changes Detected on $env:COMPUTERNAME"
            body         = @{ contentType = 'HTML'; content = (ConvertTo-ReportHtml -Changes $Changes) }
            toRecipients = @($Run.Recipient | ForEach-Object { @{ emailAddress = @{ address = $_ } } })
        }
        saveToSentItems = $false
    } | ConvertTo-Json -Depth 10

    $headers = @{ Authorization = "Bearer $token" }
    try {
        Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/users/$([uri]::EscapeDataString($Run.Sender))/sendMail" -Method Post -Headers $headers -Body $mail -ContentType 'application/json'
    }
    catch {
        Write-Error "Failed to send Graph email: $($_.Exception.Message)" -ErrorAction Continue
    }
    finally {
        $headers.Clear()
    }
}

# Creates a scheduled task that runs this script daily as SYSTEM (secret must use -SecretScope LocalMachine).
function Register-AppMonitorScheduledTask {
    param(
        [string]$TaskName = 'AppMonitor',
        [string]$ScriptPath = $PSCommandPath
    )
    $action  = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$ScriptPath`""
    $trigger = New-ScheduledTaskTrigger -Daily -At 9am
    Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Description 'Monitors app changes and sends email.' -User 'SYSTEM' -RunLevel Highest -Force
}

# ---------------------------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------------------------

if ($ProtectSecret) {
    $secret = Read-Host -Prompt 'Client secret to protect (input hidden)' -AsSecureString
    if ($secret.Length -eq 0) { throw 'No client secret entered; nothing changed.' }
    $protected = Protect-PTCCSecret -Secret $secret -Scope $SecretScope
    if ([System.IO.Path]::GetExtension($SettingsPath).ToLowerInvariant() -eq '.csv') {
        Write-PTCCSettingsFileValue -Path $SettingsPath -Setting 'ClientSecret' -Value $protected
        Write-Output ("AppMonitor {0}: ClientSecret stored in {1}, protected for {2} on {3}." -f $ScriptVersion, $SettingsPath, $SecretScope, $env:COMPUTERNAME)
    }
    else {
        Write-Output 'Paste this value into the Value cell of the ClientSecret row (it only works for this account/computer):'
        Write-Output $protected
    }
    return
}

$fileSettings = Read-PTCCSettingsFile -Path $SettingsPath
$run = Resolve-PTCCRunSetting -FileSettings $fileSettings -Bound $PSBoundParameters

$oldState = Get-State
$newState = [pscustomobject]@{ Apps = Get-InstalledApp; Processes = Get-ProcessState }
$changes = Compare-State -Old $oldState -New $newState
Send-Notification -Changes $changes -Run $run
Save-State -State $newState

# End of Script
