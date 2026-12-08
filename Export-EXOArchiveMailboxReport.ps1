#Requires -Version 5.1
<#
.SYNOPSIS
    Exports Exchange Online archive mailbox statistics to CSV.
.DESCRIPTION
    Retrieves all mailboxes with an active archive, collects statistics,
    and exports the results. Includes a real-time progress bar.
.EXAMPLE
    .\Get-ArchiveMailboxReport.ps1
.EXAMPLE
    .\Get-ArchiveMailboxReport.ps1 -OutputPath "D:\Reports\ArchiveReport.csv"
#>

[CmdletBinding()]
param(
    [string]$OutputPath = "C:\M365-Archive-Mailbox-Report.csv"
)

# ── 1. Fetch all archive mailboxes ──────────────────────────────────────────
Write-Host "Retrieving archive mailboxes..." -ForegroundColor Cyan

$users = Get-EXOMailbox -ResultSize Unlimited -Properties ArchiveStatus, ArchiveName |
    Where-Object { $_.ArchiveStatus -ne "None" }

$total   = $users.Count
$current = 0
$errors  = 0

Write-Host "Found $total archive mailbox(es). Collecting statistics...`n" -ForegroundColor Cyan

# ── 2. Process each mailbox with a progress bar ──────────────────────────────
$report = foreach ($u in $users) {
    $current++
    $pct = [int](($current / $total) * 100)

    # Color shifts: yellow → green as we progress
    $statusColor = if ($pct -lt 33) { "Yellow" }
                   elseif ($pct -lt 66) { "Cyan" }
                   else { "Green" }

    # Native PowerShell progress bar (renders in the console progress pane)
    Write-Progress `
        -Activity        "Collecting Archive Statistics" `
        -Status          "$current of $total — $($u.DisplayName)" `
        -PercentComplete $pct `
        -CurrentOperation "Querying: $($u.UserPrincipalName)"

    # Inline status line with color shift
    Write-Host ("[{0,3}%] " -f $pct) -ForegroundColor $statusColor -NoNewline
    Write-Host $u.DisplayName -ForegroundColor White

    try {
        $stats = Get-EXOMailboxStatistics -Identity $u.UserPrincipalName -Archive -ErrorAction Stop
    }
    catch {
        $stats = $null
        $errors++
        Write-Warning "  Could not retrieve archive stats for $($u.UserPrincipalName): $_"
    }

    [PSCustomObject]@{
        DisplayName        = $u.DisplayName
        UserPrincipalName  = $u.UserPrincipalName
        PrimarySmtpAddress = $u.PrimarySmtpAddress
        ArchiveStatus      = $u.ArchiveStatus
        ArchiveName        = ($u.ArchiveName -join "; ")
        ArchiveItemCount   = if ($stats) { $stats.ItemCount }     else { "N/A" }
        ArchiveTotalSize   = if ($stats) { $stats.TotalItemSize } else { "N/A" }
        LastLogonTime      = if ($stats) { $stats.LastLogonTime } else { "N/A" }
    }
}

# ── 3. Dismiss the progress bar ──────────────────────────────────────────────
Write-Progress -Activity "Collecting Archive Statistics" -Completed

# ── 4. Export & summary ──────────────────────────────────────────────────────
$report | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8

Write-Host "`n══════════════════════════════════════════" -ForegroundColor DarkCyan
Write-Host "  Report complete!" -ForegroundColor Green
Write-Host "  Mailboxes processed : $total"    -ForegroundColor White
Write-Host "  Successful          : $($total - $errors)" -ForegroundColor Green
Write-Host "  Warnings/Errors     : $errors"   -ForegroundColor $(if ($errors) { "Yellow" } else { "Green" })
Write-Host "  Output              : $OutputPath" -ForegroundColor Cyan
Write-Host "══════════════════════════════════════════`n" -ForegroundColor DarkCyan
#=================== End of script (EOS) ========================#