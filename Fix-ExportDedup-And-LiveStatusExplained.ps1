<#
.SYNOPSIS
    PATCH: Fixes the dedup logic in Export-ShareGateMigrationData.ps1 so that
    Completed sessions always win over Processing/Incomplete/Cancelled regardless
    of ZipDate. Also explains the LiveStatus "hallucination" issue (Q4).

.DESCRIPTION
    ── Q3: Does Export-ShareGateMigrationData.ps1 need updating? ─────────────
    YES. Two specific changes needed:

    CHANGE 1 — STATUS-PRIORITY DEDUP (most important)
    Current behaviour:  GROUP BY email, pick row with MAX(ZipDate)
    Problem:            A Cancelled session from June 2 beats a Completed session
                        from May 28. SERVER10 June 2 ZIP showed Report_Share,
                        purchasing.uk, pricing.pl as Cancelled → dedup discarded
                        their actual Completed records.
    Fix:                Add a status priority column before deduplication:
                          Completed  = 1  (always wins)
                          Processing = 2
                          Incomplete = 3
                          Cancelled  = 4
                        Then: GROUP BY email, ORDER BY priority ASC, ZipDate DESC
                        Pick the first row per group.

    CHANGE 2 — BLANK SOURCE ROW FILTER
    Current behaviour:  Includes a row with blank Email address (bristol.uk
                        duplicate from SERVER07 ZIP)
    Fix:                Add WHERE [Email address] IS NOT NULL AND [Email address] <> ''
                        before deduplication.

    ── Q4: Why does LiveStatus report "In Progress" when sessions are done? ────
    The Get-ShareGateTaskStatus.ps1 script queries ShareGate's LOCAL database
    on each server (not the ZIP files, not EXO). ShareGate's local DB has a known
    behaviour: once a session is added to the queue it stays in the DB as
    "InProgress" even after completion, UNTIL the ShareGate app on that server
    is restarted or the session is explicitly closed.

    This is why you see sessions started in April 2026 still showing as InProgress
    in the June 2 LiveStatus — they completed months ago but ShareGate never
    updated its local DB state for those old sessions.

    Specific examples from your data:
      SERVER03: Session started 5/5/2026 3:20PM — 2,671,312 items — still "InProgress"
                in LiveStatus. SERVER03 last ZIP was 5/5/2026. Session is done.
      SERVER05: Sessions from 4/21/2026 still "InProgress" — completed weeks ago.
      SERVER07: Two April sessions still "InProgress" in June LiveStatus.
      SERVER10: Three sessions from April/May still "InProgress".

    The LiveStatus SourceAddr/DestAddr columns are also empty for these stale sessions
    because ShareGate only populates those fields for sessions that are ACTIVELY
    running at query time — old completed sessions lose their address context.

    SUMMARY: LiveStatus = ShareGate local DB snapshot. It is NOT reliable for
    determining if a migration is truly running. Use the ZIP/AllData as the
    authoritative source for status. LiveStatus is only useful for confirming
    sessions started VERY RECENTLY (within the last few hours).

    The correct interpretation:
      InProgress + SourceAddr populated + recent StartDate → genuinely running
      InProgress + SourceAddr empty + old StartDate → stale DB entry, session done
      Error → check if server needs ShareGate update (but verify with ZIP first)
#>

# ── CHANGE 1: Status-Priority Dedup — PowerShell implementation ──────────────
# Drop-in replacement for the dedup block in Export-ShareGateMigrationData.ps1
# Replace your current dedup logic with this function:

function Invoke-StatusPriorityDedup {
    param(
        [Parameter(Mandatory)]
        [System.Collections.Generic.List[PSCustomObject]]$AllRows
    )

    # Assign numeric priority: lower = better
    $statusPriority = @{
        'Completed'  = 1
        'Processing' = 2
        'Incomplete' = 3
        'Cancelled'  = 4
    }

    # Filter blank source emails
    $filtered = $AllRows | Where-Object {
        $null -ne $_.'Email address' -and
        $_.'Email address'.ToString().Trim() -ne ''
    }

    # Group by source email address (case-insensitive)
    $grouped = $filtered | Group-Object { $_.'Email address'.ToString().Trim().ToLower() }

    $deduped = [System.Collections.Generic.List[PSCustomObject]]::new()

    foreach ($group in $grouped) {
        if ($group.Count -eq 1) {
            $deduped.Add($group.Group[0])
            continue
        }

        # Sort: priority ASC (Completed first), then ZipDate DESC (newest first)
        $best = $group.Group | Sort-Object {
            $status = $_.'Status'.ToString()
            $priority = if ($statusPriority.ContainsKey($status)) { $statusPriority[$status] } else { 99 }
            $priority
        }, {
            # Secondary sort: ZipDate descending (negate by using minus tick)
            $d = $_.'ZipDate'
            if ($d -is [datetime]) { -$d.Ticks }
            elseif ($d) { -([datetime]::Parse($d.ToString())).Ticks }
            else { 0 }
        } | Select-Object -First 1

        $deduped.Add($best)
    }

    return $deduped
}

# ── CHANGE 2: Example usage in the main script ───────────────────────────────
<#
    BEFORE (current dedup — ZipDate only):
    $allRows | Sort-Object ZipDate -Descending |
               Group-Object 'Email address' |
               ForEach-Object { $_.Group | Select-Object -First 1 }

    AFTER (status-priority dedup):
    $deduped = Invoke-StatusPriorityDedup -AllRows $allRows
#>

Write-Host "Patch loaded. Call: Invoke-StatusPriorityDedup -AllRows `$allRows" -ForegroundColor Green
Write-Host ""
Write-Host "Q4 Answer — Why LiveStatus shows 'In Progress' for completed sessions:" -ForegroundColor Cyan
Write-Host "  ShareGate's local DB does not auto-clear sessions after completion." -ForegroundColor White
Write-Host "  Sessions stay as InProgress until the app is restarted." -ForegroundColor White
Write-Host "  Rule of thumb:" -ForegroundColor White
Write-Host "    InProgress + SourceAddr populated + StartDate < 24h ago = REAL" -ForegroundColor Green
Write-Host "    InProgress + SourceAddr EMPTY     + StartDate > 24h ago = STALE" -ForegroundColor Yellow
# EOF