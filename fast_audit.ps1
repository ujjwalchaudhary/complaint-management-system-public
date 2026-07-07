# ══════════════════════════════════════════════════════════════════════════════
# fast_audit.ps1 — Use Outlook DASL filter for fast complaint search
# ══════════════════════════════════════════════════════════════════════════════

$excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
$outlook = New-Object -ComObject Outlook.Application
$ns = $outlook.GetNamespace("MAPI")
$inbox = $ns.GetDefaultFolder(6)

$wb = $null
foreach ($w in $excel.Workbooks) {
    if ($w.Name -like "*COMPLAINTSQ1*") { $wb = $w; break }
}

# ── Step 1: Collect unclosed complaints ───────────────────────────────────────
$unclosed = @()
foreach ($ws in $wb.Worksheets) {
    $name = $ws.Name
    if ($name -in @("MissingSOLs","DuplicatesLog","ClosureLog")) { continue }
    $lastRow = $ws.UsedRange.Rows.Count
    if ($lastRow -lt 2) { continue }
    for ($r = 2; $r -le $lastRow; $r++) {
        $comp = [string]$ws.Cells($r, 1).Text.Trim()
        $status = [string]$ws.Cells($r, 15).Text.Trim()
        $tentDate = [string]$ws.Cells($r, 10).Text.Trim()
        if ($status.ToUpper() -ne "CLOSED" -and $comp -ne "" -and $comp -ne "None") {
            $unclosed += [PSCustomObject]@{
                Comp = $comp; Sheet = $name; Tent = $tentDate
                HasClosure = $false; ClosureSubj = ""
            }
        }
    }
}

Write-Host "Unclosed complaints: $($unclosed.Count)"

# ── Step 2: For each complaint, use Outlook Restrict filter ───────────────────
# This is MUCH faster than scanning all items
$progress = 0
foreach ($c in $unclosed) {
    $progress++
    $base = $c.Comp.Split("/")[0].Trim()

    # Use Restrict to filter inbox items containing the complaint number
    # Only search Subject (fast) not Body
    $filter = "[Subject] Like '*$base*'"
    try {
        $filtered = $inbox.Items.Restrict($filter)
        foreach ($item in $filtered) {
            $subj = [string]$item.Subject
            $body = [string]$item.Body
            $sL = $subj.ToLower()
            $bL = $body.ToLower()
            if ($sL.Contains("clos") -or $bL.Contains("clos") -or $sL.Contains("resolv") -or $bL.Contains("resolv")) {
                $c.HasClosure = $true
                $c.ClosureSubj = $subj.Substring(0, [Math]::Min(80, $subj.Length))
                break
            }
        }
    } catch {
        # Fallback: skip this one
    }

    if ($progress % 20 -eq 0) {
        Write-Host "  $progress / $($unclosed.Count) checked..."
    }
}

# ── Step 3: Report ────────────────────────────────────────────────────────────
$withClosure = ($unclosed | Where-Object { $_.HasClosure }).Count
$withoutClosure = ($unclosed | Where-Object { -not $_.HasClosure }).Count

Write-Host ""
Write-Host "============================================================"
Write-Host "COMPLAINT CLOSURE AUDIT REPORT"
Write-Host "============================================================"
Write-Host "Total unclosed in Excel:  $($unclosed.Count)"
Write-Host "Closure email found:      $withClosure"
Write-Host "NEEDS CLOSURE UPDATE:     $withoutClosure"
Write-Host "============================================================"

if ($withoutClosure -gt 0) {
    Write-Host ""
    Write-Host "NEEDS CLOSURE UPDATE:"
    foreach ($c in ($unclosed | Where-Object { -not $_.HasClosure })) {
        Write-Host "  $($c.Comp) | $($c.Sheet) | Tent: $($c.Tent)"
    }
}

if ($withClosure -gt 0) {
    Write-Host ""
    Write-Host "CLOSURE FOUND:"
    foreach ($c in ($unclosed | Where-Object { $_.HasClosure })) {
        Write-Host "  $($c.Comp) | $($c.ClosureSubj)"
    }
}
