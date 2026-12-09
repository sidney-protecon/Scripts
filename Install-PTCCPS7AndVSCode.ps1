#Requires -Version 5.1
<#
.SYNOPSIS
    Installs PowerShell 7 and VS Code on one or more remote servers over WinRM.

.DESCRIPTION
    Takes server names from the pipeline or -Name, opens a WinRM session to each (with -Credential,
    or the current Windows sign-in when none is given) and installs PowerShell 7 and VS Code
    silently. A server that already has the product is reported as AlreadyInstalled and left alone,
    so reruns are safe.

    Accepts FQDNs, short names and IP addresses. Leading whitespace and "N " numbering (as left by
    formatted list output) are trimmed from piped names. An IP address target is added to this
    machine's WinRM TrustedHosts list when it is not already covered (needs an elevated console).

    Installers: -PS7Installer / -VSCodeInstaller can point to installers already on the target
    (a path as seen by the target server). Without them, each target downloads the latest stable
    PowerShell 7 MSI from GitHub and the VS Code system installer from Microsoft.

.PARAMETER Name
    One or more server names, FQDNs or IP addresses. Accepts pipeline input, for example
    Import-Excel .\Servers.xlsx | Select-Object -ExpandProperty Hostname.

.PARAMETER Credential
    Account for the WinRM sessions (an administrator on the targets). Default: the current
    Windows sign-in (integrated authentication).

.PARAMETER PS7Installer
    Optional path, on the target server, to a PowerShell 7 .msi already staged there.

.PARAMETER VSCodeInstaller
    Optional path, on the target server, to a VS Code installer already staged there.

.PARAMETER SkipVSCode
    Installs PowerShell 7 only.

.PARAMETER SkipPS7
    Installs VS Code only.

.PARAMETER Version
    Prints the script version and exits. Alias: -v.

.EXAMPLE
    Import-Excel .\Servers.xlsx | Select-Object -ExpandProperty Hostname | .\Install-PTCCPS7AndVSCode.ps1 -WhatIf

    Opens a session to every server in the list and shows what would be installed.

.EXAMPLE
    .\Install-PTCCPS7AndVSCode.ps1 -Name 'SERVER01.contoso.com', 'SERVER02.contoso.com' -Credential (Get-Credential)

.EXAMPLE
    .\Install-PTCCPS7AndVSCode.ps1 -Name '10.0.0.15' -SkipVSCode

    PowerShell 7 only, on an IP target (adds it to TrustedHosts; run elevated).

.NOTES
    Version     : 2.0.0
    Author      : Sidney Robin, ProteconCorp, LLC
    Assisted by : ProteconCorp, LLC's commercially containerized AI
    Contact     : sidney.robin@protecontech.com
    Copyright   : (c) 2026 ProteconCorp, LLC. All rights reserved.
    Licence     : Proprietary to ProteconCorp, LLC. Not for distribution without written
                  authorization from ProteconCorp, LLC.
    Updated     : 2026-12-09
    Shell       : Windows PowerShell 5.1 or PowerShell 7 (runs locally; targets need WinRM)

    Targets need WinRM: on each target (as administrator) Enable-PSRemoting -Force.
    Changes made: installs software on the targets; may add IP targets to this machine's
    TrustedHosts. Both are skipped under -WhatIf.

    Changelog
    2.0.0 (2026-12-09) Renamed from Install-PS7AndVSCode.ps1 (ProteconCorp, LLC naming) and made
                       client-neutral: no client server names in the help; the automatic load of a
                       client credential store (a separate credential loader script) is removed, so
                       -Credential or the current Windows sign-in is used. Bug fix: both remote install
                       blocks ended with "return if (...)", which PowerShell runs as a command named
                       "if", so the install ran but its result was lost and every server reported an
                       unknown result; results are now returned and shown. -WhatIf now goes through
                       ShouldProcess (the old check compared $WhatIfPreference to 'Continue' and could
                       miss it); a server reports OK only when every requested install succeeded or was
                       already present; exit code 1 when any server fails. -Version/-v,
                       Write-Information instead of Write-Host, labelled attribution block.
    Earlier versions were client-specific; their history is kept in the client project
    records, not in this script.
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(ValueFromPipeline = $true, ValueFromPipelineByPropertyName = $true, Position = 0)]
    [string[]]$Name,

    [System.Management.Automation.PSCredential]$Credential = $null,

    [string]$PS7Installer    = '',
    [string]$VSCodeInstaller = '',

    [switch]$SkipVSCode,
    [switch]$SkipPS7,

    [Alias('v')]
    [switch]$Version
)

begin {
    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Continue'
    $InformationPreference = 'Continue'

    $ScriptName = 'Install-PTCCPS7AndVSCode'
    $ScriptVersion = '2.0.0'
    if ($Version) {
        Write-Output "$ScriptName $ScriptVersion"
        exit 0
    }

    # Filled in process{} and used in end{}.
    $allServers = [System.Collections.Generic.List[string]]::new()

    function Write-Step { param([string]$m) Write-Information -MessageData "  -> $m" }
    function Write-Ok   { param([string]$m) Write-Information -MessageData "  OK $m" }
    function Write-Warn { param([string]$m) Write-Warning -Message $m }
    function Write-Fail { param([string]$m) Write-Information -MessageData "  XX $m" }

    $started = Get-Date
    Write-Information -MessageData ''
    Write-Information -MessageData '==========================================================='
    Write-Information -MessageData "   $ScriptName $ScriptVersion - PowerShell 7 + VS Code"
    Write-Information -MessageData "   Started : $($started.ToString('yyyy-MM-dd HH:mm:ss zzz'))"
    Write-Information -MessageData "   Account : $(if ($Credential) { $Credential.UserName } else { 'current Windows sign-in' })"
    Write-Information -MessageData '==========================================================='
}

process {
    # Trim whitespace and any leading "N " numbering left by formatted list output,
    # for example "  1 SERVER01.contoso.com" -> "SERVER01.contoso.com".
    if ($Name) {
        foreach ($n in $Name) {
            $clean = ($n.Trim() -replace '^\s*\d+\s+', '').Trim()
            if ($clean) { $allServers.Add($clean) }
        }
    }
}

end {
    if ($allServers.Count -eq 0) {
        Write-Fail 'No server names received.'
        Write-Information -MessageData '  Usage examples:'
        Write-Information -MessageData "    Import-Excel 'Servers.xlsx' | Select-Object -ExpandProperty Hostname | .\Install-PTCCPS7AndVSCode.ps1"
        Write-Information -MessageData "    .\Install-PTCCPS7AndVSCode.ps1 -Name 'SERVER01.contoso.com'"
        exit 1
    }

    $banner = '   Targets :'
    $idx = 0
    foreach ($s in $allServers) {
        $idx++
        $banner += "  $idx $s  |"
    }
    Write-Information -MessageData $banner.TrimEnd('|')
    Write-Information -MessageData '==========================================================='

    $ps7Block = {
        param($localInstaller)
        $ps7 = Get-Command -Name pwsh -ErrorAction SilentlyContinue
        if ($ps7) {
            $ver = & pwsh -NoProfile -Command '$PSVersionTable.PSVersion.ToString()' 2>$null
            return "AlreadyInstalled:$ver"
        }
        $msiPath = $localInstaller
        if (-not $msiPath -or -not (Test-Path -LiteralPath $msiPath)) {
            try {
                $rel = Invoke-RestMethod -Uri 'https://api.github.com/repos/PowerShell/PowerShell/releases/latest' -ErrorAction Stop
                $asset = @($rel.assets | Where-Object -FilterScript { $_.name -like '*win-x64.msi' })[0]
                $url = $asset.browser_download_url
            }
            catch { return "Error:CannotGetDownloadUrl ($($_.Exception.Message))" }
            $msiPath = Join-Path -Path $env:TEMP -ChildPath 'PS7_Install.msi'
            Invoke-WebRequest -Uri $url -OutFile $msiPath -UseBasicParsing -ErrorAction Stop
        }
        $proc = Start-Process -FilePath msiexec.exe `
            -ArgumentList "/i `"$msiPath`" /quiet /norestart ADD_EXPLORER_CONTEXT_MENU_OPENPOWERSHELL=1 ENABLE_PSREMOTING=1 REGISTER_MANIFEST=1" `
            -Wait -PassThru
        $result = if ($proc.ExitCode -in @(0, 3010)) { "Installed:$($proc.ExitCode)" } else { "Error:ExitCode$($proc.ExitCode)" }
        return $result
    }

    $codeBlock = {
        param($localInstaller)
        foreach ($p in @("$env:LOCALAPPDATA\Programs\Microsoft VS Code\Code.exe", "$env:ProgramFiles\Microsoft VS Code\Code.exe")) {
            if (Test-Path -LiteralPath $p) { return "AlreadyInstalled:$p" }
        }
        $exePath = $localInstaller
        if (-not $exePath -or -not (Test-Path -LiteralPath $exePath)) {
            $exePath = Join-Path -Path $env:TEMP -ChildPath 'VSCodeSetup.exe'
            Invoke-WebRequest -Uri 'https://code.visualstudio.com/sha/download?build=stable&os=win32-x64' -OutFile $exePath -UseBasicParsing -ErrorAction Stop
        }
        $proc = Start-Process -FilePath $exePath `
            -ArgumentList '/VERYSILENT /NORESTART /MERGETASKS=!runcode,addcontextmenufiles,addcontextmenufolders,associatewithfiles,addtopath' `
            -Wait -PassThru
        $result = if ($proc.ExitCode -eq 0) { 'Installed:0' } else { "Error:ExitCode$($proc.ExitCode)" }
        return $result
    }

    $results = [System.Collections.Generic.List[PSObject]]::new()
    $idx = 0

    foreach ($server in $allServers) {
        $idx++
        $label = "$idx $server"
        Write-Information -MessageData ''
        Write-Information -MessageData "----   $label (REMOTE) ----"

        # IP addresses must be in TrustedHosts.
        if ($server -match '^\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}$') {
            $trusted = (Get-Item -Path WSMan:\localhost\Client\TrustedHosts -ErrorAction SilentlyContinue).Value
            if ($trusted -ne '*' -and $trusted -notlike "*$server*") {
                if ($PSCmdlet.ShouldProcess('WSMan:\localhost\Client\TrustedHosts', "Add $server")) {
                    try {
                        $newVal = if ($trusted) { "$trusted,$server" } else { $server }
                        Set-Item -Path WSMan:\localhost\Client\TrustedHosts -Value $newVal -Force -ErrorAction Stop
                        Write-Ok "Added $server to TrustedHosts."
                    }
                    catch {
                        Write-Fail "Cannot update TrustedHosts (run PowerShell as Administrator): $($_.Exception.Message)"
                        $results.Add([PSCustomObject]@{ Server = $server; Status = 'Failed'; PS7 = ''; VSCode = ''; Error = 'TrustedHosts blocked' })
                        continue
                    }
                }
            }
        }

        Write-Step "Opening WinRM session to $label..."
        $sessionParams = @{ ComputerName = $server; ErrorAction = 'Stop' }
        if ($Credential) { $sessionParams['Credential'] = $Credential }

        $session = $null
        try {
            $session = New-PSSession @sessionParams
            Write-Ok "Session opened (Id: $($session.Id))"
        }
        catch {
            $errMsg = $_.ToString()
            Write-Fail "[$label][ERROR] $errMsg"
            if ($errMsg -like '*TrustedHosts*') {
                Write-Warn "Fix: run as Administrator on THIS machine: Set-Item WSMan:\localhost\Client\TrustedHosts -Value `"$server`" -Force"
            }
            elseif ($errMsg -like '*Access is denied*' -or $errMsg -like '*credentials*') {
                Write-Warn "Fix: check that the account is an administrator on $server"
            }
            elseif ($errMsg -like '*WinRM*' -or $errMsg -like '*WSMan*') {
                Write-Warn "Fix: run on $server as Administrator: Enable-PSRemoting -Force"
            }
            $results.Add([PSCustomObject]@{ Server = $server; Status = 'Failed'; PS7 = ''; VSCode = ''; Error = $errMsg })
            continue
        }

        try {
            $what = @(if (-not $SkipPS7) { 'PowerShell 7' }; if (-not $SkipVSCode) { 'VS Code' }) -join ' and '
            if (-not $PSCmdlet.ShouldProcess($server, "Install $what")) {
                $results.Add([PSCustomObject]@{ Server = $server; Status = 'WhatIf'; PS7 = ''; VSCode = ''; Error = '' })
                continue
            }

            $ps7Result = ''
            $codeResult = ''
            if (-not $SkipPS7) {
                Write-Step "Installing PowerShell 7 on $server..."
                $ps7Result = [string](@(Invoke-Command -Session $session -ScriptBlock $ps7Block -ArgumentList $PS7Installer) | Select-Object -Last 1)
                if ($ps7Result -like 'AlreadyInstalled:*') { Write-Ok "PS7 already installed: $($ps7Result -replace 'AlreadyInstalled:', '')" }
                elseif ($ps7Result -like 'Installed:*') { Write-Ok "PS7 installed (exit code $($ps7Result -replace 'Installed:', ''))" }
                else { Write-Warn "PS7 result on ${server}: $(if ($ps7Result) { $ps7Result } else { 'no result returned' })" }
            }
            if (-not $SkipVSCode) {
                Write-Step "Installing VS Code on $server..."
                $codeResult = [string](@(Invoke-Command -Session $session -ScriptBlock $codeBlock -ArgumentList $VSCodeInstaller) | Select-Object -Last 1)
                if ($codeResult -like 'AlreadyInstalled:*') { Write-Ok 'VS Code already installed.' }
                elseif ($codeResult -like 'Installed:*') { Write-Ok 'VS Code installed.' }
                else { Write-Warn "VS Code result on ${server}: $(if ($codeResult) { $codeResult } else { 'no result returned' })" }
            }

            $okValues = '^(Installed|AlreadyInstalled):'
            $ps7Ok = $SkipPS7 -or ($ps7Result -match $okValues)
            $codeOk = $SkipVSCode -or ($codeResult -match $okValues)
            if ($ps7Ok -and $codeOk) {
                $results.Add([PSCustomObject]@{ Server = $server; Status = 'OK'; PS7 = $ps7Result; VSCode = $codeResult; Error = '' })
                Write-Ok "Done: $server"
            }
            else {
                $results.Add([PSCustomObject]@{ Server = $server; Status = 'Failed'; PS7 = $ps7Result; VSCode = $codeResult; Error = 'Install did not report success' })
                Write-Fail "Install did not report success on $server"
            }
        }
        catch {
            $errMsg = $_.ToString()
            Write-Fail "Error on $server : $errMsg"
            $results.Add([PSCustomObject]@{ Server = $server; Status = 'Failed'; PS7 = ''; VSCode = ''; Error = $errMsg })
        }
        finally {
            if ($session) { Remove-PSSession -Session $session -ErrorAction SilentlyContinue }
        }
    }

    $ok     = @($results | Where-Object -FilterScript { $_.Status -eq 'OK' }).Count
    $failed = @($results | Where-Object -FilterScript { $_.Status -eq 'Failed' }).Count
    $whatif = @($results | Where-Object -FilterScript { $_.Status -eq 'WhatIf' }).Count

    Write-Information -MessageData ''
    Write-Information -MessageData '==========================================================='
    Write-Information -MessageData "   Summary ($ScriptName $ScriptVersion)"
    Write-Information -MessageData '==========================================================='
    Write-Information -MessageData ('   Total   : {0}' -f $results.Count)
    Write-Information -MessageData ('   Success : {0}' -f $ok)
    Write-Information -MessageData ('   Failed  : {0}' -f $failed)
    if ($whatif -gt 0) { Write-Information -MessageData ('   WhatIf  : {0} (nothing installed)' -f $whatif) }

    if ($failed -gt 0) {
        Write-Information -MessageData ''
        Write-Information -MessageData '   Failed servers:'
        $results | Where-Object -FilterScript { $_.Status -eq 'Failed' } | ForEach-Object -Process {
            Write-Information -MessageData ('     - {0} : {1}' -f $_.Server, ($_.Error -split '\n')[0])
        }
        Write-Information -MessageData ''
        Write-Information -MessageData '   Common fixes:'
        Write-Information -MessageData '     1. Enable WinRM on the server (as Administrator on the target): Enable-PSRemoting -Force'
        Write-Information -MessageData "     2. IP targets: add to TrustedHosts on THIS machine: Set-Item WSMan:\localhost\Client\TrustedHosts -Value '<ip>' -Force"
        Write-Information -MessageData '     3. Check that the account is a local administrator on the target.'
    }
    Write-Information -MessageData "   Ended   : $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz'))"
    Write-Information -MessageData ''
    if ($failed -gt 0) { exit 1 }
}

# End of Script
