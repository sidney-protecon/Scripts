Param(
    [Parameter(Mandatory = $True)]
    [String]$SharepointURL,

    [Parameter(Mandatory = $True)]
    [String]$UsersFilePath,

    [Parameter(Mandatory = $False)]
    [String]$ReportPath = ".\OneDrive_Provisioning_Report_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
)

# ── Connect ────────────────────────────────────────────────────────────────────
Write-Host "`nConnecting to SharePoint Online..." -ForegroundColor Cyan
Connect-SPOService -Url $SharepointURL

# ── Load users from file (any size) ───────────────────────────────────────────
$extension = [System.IO.Path]::GetExtension($UsersFilePath).ToLower()

switch ($extension) {
    ".txt"  { $users = Get-Content -Path $UsersFilePath }
    ".csv"  { $users = Import-Csv -Path $UsersFilePath | Select-Object -ExpandProperty UserPrincipalName }
    ".xlsx" {
        if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
            Write-Host "Installing ImportExcel module..." -ForegroundColor Yellow
            Install-Module ImportExcel -Scope CurrentUser -Force
        }
        Import-Module ImportExcel
        $users = Import-Excel -Path $UsersFilePath | Select-Object -ExpandProperty UserPrincipalName
    }
    default { Write-Error "Unsupported file type: $extension. Use .txt, .csv, or .xlsx"; exit }
}

# ── Remove blanks/duplicates — works for any number of users ──────────────────
$users = $users | Where-Object { $_ -match '\S' } | Sort-Object -Unique
$totalUsers = $users.Count
Write-Host "Total unique users loaded: $totalUsers`n" -ForegroundColor Cyan

if ($totalUsers -eq 0) {
    Write-Error "No valid users found in file. Please check the file and column name."
    Disconnect-SPOService
    exit
}

# ── Report tracking ────────────────────────────────────────────────────────────
$report = [System.Collections.Generic.List[PSCustomObject]]::new()

$alreadyProvisioned = 0
$submitted          = 0
$failed             = 0
$skippedOther       = 0

# ── Pre-check: build expected OneDrive URL and test directly ───────────────────
# This avoids slow/unreliable Owner filter and prevents false skips from throttling
$toProvision = [System.Collections.Generic.List[string]]::new()
$personalSiteRoot = $SharepointURL -replace "-admin\.sharepoint\.com", "-my.sharepoint.com"

Write-Host "Pre-checking provisioning status for $totalUsers users..." -ForegroundColor Cyan
Write-Host "(Using personal site URL pattern — faster and throttle-resistant)`n" -ForegroundColor DarkGray

$counter = 0
foreach ($upn in $users) {
    $counter++
    Write-Progress -Activity "Pre-checking users" `
                   -Status "$counter of $totalUsers — $upn" `
                   -PercentComplete (($counter / $totalUsers) * 100)

    try {
        # Build expected OneDrive URL from UPN
        # e.g. john.doe@contoso.com -> /personal/john_doe_contoso_com
        $sanitized   = ($upn -replace '[\.\-]', '_' -replace '@', '_').ToLower()
        $expectedUrl = "$personalSiteRoot/personal/$sanitized"

        $site = Get-SPOSite -Identity $expectedUrl -ErrorAction Stop

        # If we get here, the site exists
        Write-Host "  [SKIP]  $upn — already provisioned" -ForegroundColor DarkGray
        $alreadyProvisioned++
        $report.Add([PSCustomObject]@{
            UserPrincipalName = $upn
            Status            = "Skipped"
            Reason            = "OneDrive already provisioned"
            OneDriveUrl       = $site.Url
            Timestamp         = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
        })

    } catch [Microsoft.SharePoint.Client.ServerException] {
        # Site not found = needs provisioning
        $toProvision.Add($upn)

    } catch {
        # Any other error (permissions, throttling, etc.) — log and skip
        Write-Host "  [WARN]  $upn — could not check status: $_" -ForegroundColor Yellow
        $skippedOther++
        $report.Add([PSCustomObject]@{
            UserPrincipalName = $upn
            Status            = "Skipped"
            Reason            = "Pre-check error: $_"
            OneDriveUrl       = ""
            Timestamp         = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
        })
    }
}

Write-Progress -Activity "Pre-checking users" -Completed
Write-Host "`nPre-check complete." -ForegroundColor Cyan
Write-Host "  To provision    : $($toProvision.Count)" -ForegroundColor White
Write-Host "  Already exists  : $alreadyProvisioned"   -ForegroundColor DarkGray
Write-Host "  Skipped (errors): $skippedOther`n"       -ForegroundColor Yellow

# ── Re-connect before batching to avoid token expiry after long pre-check ──────
if ($toProvision.Count -gt 0) {
    Write-Host "Re-connecting to SharePoint before provisioning (prevents token expiry)..." -ForegroundColor Cyan
    Disconnect-SPOService -ErrorAction SilentlyContinue
    Connect-SPOService -Url $SharepointURL

    # ── Dynamic batching — 199 per batch, handles any number of users ──────────
    # Batch count is calculated at runtime, no hardcoding needed
    $batchSize    = 199
    $batchNumber  = 0
    $totalBatches = [Math]::Ceiling($toProvision.Count / $batchSize)

    Write-Host "Provisioning $($toProvision.Count) users across $totalBatches batch(es) of up to $batchSize...`n" -ForegroundColor Cyan

    for ($i = 0; $i -lt $toProvision.Count; $i += $batchSize) {
        # Slice the next batch dynamically — works for 1 user or 100,000
        $end   = [Math]::Min($i + $batchSize - 1, $toProvision.Count - 1)
        $batch = $toProvision[$i..$end]
        $batchNumber++

        Write-Host "Processing batch $batchNumber of $totalBatches ($($batch.Count) users)..." -ForegroundColor Cyan

        try {
            Request-SPOPersonalSite -UserEmails $batch -NoWait -ErrorAction Stop

            foreach ($upn in $batch) {
                $submitted++
                Write-Host "  [OK]  $upn" -ForegroundColor Green
                $report.Add([PSCustomObject]@{
                    UserPrincipalName = $upn
                    Status            = "Submitted"
                    Reason            = "Provisioning request sent successfully"
                    OneDriveUrl       = ""
                    Timestamp         = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
                })
            }
        } catch {
            Write-Host "  [ERROR] Batch $batchNumber failed: $_" -ForegroundColor Red

            foreach ($upn in $batch) {
                $failed++
                $report.Add([PSCustomObject]@{
                    UserPrincipalName = $upn
                    Status            = "Failed"
                    Reason            = "Batch error: $_"
                    OneDriveUrl       = ""
                    Timestamp         = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
                })
            }
        }

        # Brief pause between batches to avoid throttling
        Start-Sleep -Milliseconds 655
    }
} else {
    Write-Host "No users require provisioning. Skipping batch step." -ForegroundColor Yellow
}

# ── Export report ──────────────────────────────────────────────────────────────
$report | Export-Csv -Path $ReportPath -NoTypeInformation -Encoding UTF8
Write-Host "`nReport saved to: $ReportPath" -ForegroundColor Cyan

# ── Summary ────────────────────────────────────────────────────────────────────
Write-Host "`n-----------------------------------------" -ForegroundColor White
Write-Host " PROVISIONING SUMMARY"                       -ForegroundColor White
Write-Host "-----------------------------------------"   -ForegroundColor White
Write-Host " Total users in file  : $totalUsers"
Write-Host " Submitted            : $submitted"          -ForegroundColor Green
Write-Host " Already provisioned  : $alreadyProvisioned" -ForegroundColor DarkGray
Write-Host " Failed               : $failed"             -ForegroundColor Red
Write-Host " Skipped (errors)     : $skippedOther"       -ForegroundColor Yellow
Write-Host "-----------------------------------------`n" -ForegroundColor White

Disconnect-SPOService