# ══════════════════════════════════════════════════════════════════════════════
# check_complaints_v2.ps1 — Cross-check OPEN complaints vs Outlook closures
# ══════════════════════════════════════════════════════════════════════════════

$excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
$outlook = New-Object -ComObject Outlook.Application
$namespace = $outlook.GetNamespace("MAPI")
$inbox = $namespace.GetDefaultFolder(6)

$wb = $null
foreach ($w in $excel.Workbooks) {
    if ($w.Name -like "*COMPLAINTSQ1*") { $wb = $w; break }
}
if (-not $wb) { Write-Host "COMPLAINTSQ1 not found"; exit 1 }

$openComplaints = @()

foreach ($ws in $wb.Worksheets) {
    $name = $ws.Name
    if ($name -in @("MissingSOLs","DuplicatesLog","ClosureLog")) { continue }

    $lastRow = $ws.UsedRange.Rows.Count
    if ($lastRow -lt 2) { continue }

    # Read arrays properly using Range
    $compRange = $ws.Range($ws.Cells(2,1), $ws.Cells($lastRow,1)).Value2
    $statusRange = $ws.Range($ws.Cells(2,11), $ws.Cells($lastRow,11)).Value2
    $recvRange = $ws.Range($ws.Cells(2,8), $ws.Cells($lastRow,8)).Value2
    $tentRange = $ws.Range($ws.Cells(2,10), $ws.Cells($lastRow,10)).Value2

    for ($r = 1; $r -lt $lastRow; $r++) {
        $compNo = if ($compRange -is [array]) { [string]($compRange[$r]) } else { "" }
        $status = if ($statusRange -is [array]) { [string]($statusRange[$r]).Trim().ToUpper() } else { "" }
        $recvDate = if ($recvRange -is [array]) { [string]($recvRange[$r]) } else { "" }
        $tentDate = if ($tentRange -is [array]) { [string]($tentRange[$r]) } else { "" }

        if ($status -eq "OPEN" -and $compNo -and $compNo -ne "") {
            $openComplaints += [PSCustomObject]@{
                ComplaintNo   = $compNo
                Sheet         = $name
                ReceivedDate  = $recvDate
                TentativeDate = $tentDate
                HasClosure    = $false
                ClosureSubject = ""
            }
        }
    }
}

Write-Host "OPEN complaints found: $($openComplaints.Count)"
Write-Host ""

# ── Search Inbox for closures ─────────────────────────────────────────────────
Write-Host "Scanning Outlook Inbox for closure emails..."
$items = $inbox.Items
$items.Sort("[ReceivedTime]", $true)
$total = $items.Count
Write-Host "Total Inbox items: $total"

foreach ($comp in $openComplaints) {
    $base = $comp.ComplaintNo.Split("/")[0].Trim()
    $baseU = $base.ToUpper()

    for ($i = 1; $i -le $total; $i++) {
        try {
            $item = $items.Item($i)
            $subj = [string]$item.Subject
            $body = [string]$item.Body

            if ($subj.ToUpper().Contains($baseU) -or $body.ToUpper().Contains($baseU)) {
                $sLower = $subj.ToLower()
                $bLower = $body.ToLower()

                $closureWords = @("closure","closed","close","resolved","resolve")
                foreach ($w in $closureWords) {
                    if ($sLower.Contains($w) -or $bLower.Contains($w)) {
                        $comp.HasClosure = $true
                        $comp.ClosureSubject = $subj.Substring(0, [Math]::Min(100, $subj.Length))
                        break
                    }
                }
                if ($comp.HasClosure) { break }
            }
        } catch { continue }
    }
}

# ── Summary ───────────────────────────────────────────────────────────────────
$closed = ($openComplaints | Where-Object { $_.HasClosure }).Count
$open = ($openComplaints | Where-Object { -not $_.HasClosure }).Count

Write-Host ""
Write-Host "============================================================"
Write-Host "COMPLAINT CLOSURE AUDIT REPORT"
Write-Host "============================================================"
Write-Host "Total OPEN complaints:     $($openComplaints.Count)"
Write-Host "Closure email found:       $closed"
Write-Host "NEEDS CLOSURE UPDATE:      $open"
Write-Host "============================================================"
Write-Host ""

if ($open -gt 0) {
    Write-Host "COMPLAINTS WITHOUT CLOSURE IN INBOX:"
    Write-Host "------------------------------------------------------------"
    foreach ($c in ($openComplaints | Where-Object { -not $_.HasClosure })) {
        Write-Host "  $($c.ComplaintNo) | $($c.Sheet) | Tent: $($c.TentativeDate)"
    }
}

if ($closed -gt 0) {
    Write-Host ""
    Write-Host "COMPLAINTS WITH CLOSURE FOUND:"
    Write-Host "------------------------------------------------------------"
    foreach ($c in ($openComplaints | Where-Object { $_.HasClosure })) {
        Write-Host "  $($c.ComplaintNo) | $($c.ClosureSubject)"
    }
}

Write-Host ""
Write-Host "READ-ONLY REPORT. No files modified."
