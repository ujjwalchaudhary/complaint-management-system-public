# ══════════════════════════════════════════════════════════════════════════════
# check_open_complaints.ps1 — Compare OPEN complaints vs Outlook closures
# READ-ONLY: just reports, doesn't modify anything
# ══════════════════════════════════════════════════════════════════════════════

# ── Connect to Excel ──────────────────────────────────────────────────────────
$excel = $null
try {
    $excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
    Write-Host "Connected to Excel."
} catch {
    Write-Host "ERROR: Excel is not running. Open COMPLAINTSQ1.xlsm first."
    exit 1
}

# ── Connect to Outlook ────────────────────────────────────────────────────────
$outlook = $null
try {
    $outlook = New-Object -ComObject Outlook.Application
    Write-Host "Connected to Outlook."
} catch {
    Write-Host "ERROR: Cannot connect to Outlook."
    exit 1
}

$namespace = $outlook.GetNamespace("MAPI")
$inbox = $namespace.GetDefaultFolder(6)  # 6 = olFolderInbox

# ── Read OPEN complaints from COMPLAINTSQ1 ───────────────────────────────────
$wb = $null
foreach ($w in $excel.Workbooks) {
    if ($w.Name -like "*COMPLAINTSQ1*") {
        $wb = $w
        break
    }
}
if (-not $wb) {
    Write-Host "ERROR: COMPLAINTSQ1 workbook not found."
    exit 1
}

Write-Host "Workbook: $($wb.Name)"
Write-Host ""

$openComplaints = @()
$sheets = $wb.Worksheets

foreach ($ws in $sheets) {
    $sheetName = $ws.Name
    if ($sheetName -in @("MissingSOLs", "DuplicatesLog", "ClosureLog")) { continue }

    $lastRow = $ws.Cells($ws.Rows.Count, 1).End(-4162).Row
    if ($lastRow -lt 2) { continue }

    # Read complaint numbers (Col A), status (Col K), received date (Col H), tentative (Col J)
    $comps = $ws.Range($ws.Cells(2, 1), $ws.Cells($lastRow, 1)).Value
    $statuses = $ws.Range($ws.Cells(2, 11), $ws.Cells($lastRow, 11)).Value
    $recvDates = $ws.Range($ws.Cells(2, 8), $ws.Cells($lastRow, 8)).Value
    $tentDates = $ws.Range($ws.Cells(2, 10), $ws.Cells($lastRow, 10)).Value

    for ($r = 0; $r -lt ($lastRow - 1); $r++) {
        $compNo = ""
        if ($comps -is [array]) {
            if ($comps[$r] -is [array]) { $compNo = [string]$comps[$r][0] }
            else { $compNo = [string]$comps[$r] }
        }
        $compNo = $compNo.Trim()

        $status = ""
        if ($statuses -is [array]) {
            if ($statuses[$r] -is [array]) { $status = [string]$statuses[$r][0] }
            else { $status = [string]$statuses[$r] }
        }
        $status = $status.Trim().ToUpper()

        if ($status -eq "OPEN" -and $compNo -and $compNo -ne "None" -and $compNo -ne "") {
            $recvDate = ""
            if ($recvDates -is [array]) {
                if ($recvDates[$r] -is [array]) { $recvDate = [string]$recvDates[$r][0] }
                else { $recvDate = [string]$recvDates[$r] }
            }

            $tentDate = ""
            if ($tentDates -is [array]) {
                if ($tentDates[$r] -is [array]) { $tentDate = [string]$tentDates[$r][0] }
                else { $tentDate = [string]$tentDates[$r] }
            }

            $openComplaints += [PSCustomObject]@{
                ComplaintNo  = $compNo
                Sheet        = $sheetName
                ReceivedDate = $recvDate
                TentativeDate = $tentDate
                HasClosure   = $false
                ClosureSubject = ""
            }
        }
    }
}

Write-Host "OPEN complaints found: $($openComplaints.Count)"
Write-Host ""

# ── Search Outlook Inbox for closures ─────────────────────────────────────────
Write-Host "Searching Outlook Inbox for closure emails..."
$inboxItems = $inbox.Items
$inboxItems.Sort("[ReceivedTime]", $true)

$closureKeywords = @("closure", "closed", "close", "resolved", "resolved", "complaint close")

foreach ($comp in $openComplaints) {
    $compNo = $comp.ComplaintNo
    $baseComp = $compNo.Split("/")[0].Trim()

    # Search inbox for emails mentioning this complaint number
    for ($i = 1; $i -le $inboxItems.Count; $i++) {
        try {
            $item = $inboxItems.Item($i)
            $subj = [string]$item.Subject
            $body = [string]$item.Body

            if ($subj -like "*$baseComp*" -or $body -like "*$baseComp*") {
                # Check if it's a closure-related email
                $subjLower = $subj.ToLower()
                $bodyLower = $body.ToLower()

                foreach ($kw in $closureKeywords) {
                    if ($subjLower -like "*$kw*" -or $bodyLower -like "*$kw*") {
                        $comp.HasClosure = $true
                        $comp.ClosureSubject = $subj
                        break
                    }
                }

                # Also check if complaint number appears with "close" nearby
                if (-not $comp.HasClosure) {
                    if ($bodyLower -match "complaint.*$baseComp.*close" -or $bodyLower -match "close.*complaint.*$baseComp") {
                        $comp.HasClosure = $true
                        $comp.ClosureSubject = $subj
                    }
                }

                if ($comp.HasClosure) { break }
            }
        } catch { continue }
    }
}

# ── Summary Report ────────────────────────────────────────────────────────────
$withClosure = ($openComplaints | Where-Object { $_.HasClosure }).Count
$withoutClosure = ($openComplaints | Where-Object { -not $_.HasClosure }).Count

Write-Host ""
Write-Host "============================================================"
Write-Host "SUMMARY REPORT"
Write-Host "============================================================"
Write-Host "Total OPEN complaints: $($openComplaints.Count)"
Write-Host "With closure in Inbox: $withClosure"
Write-Host "WITHOUT closure (need update): $withoutClosure"
Write-Host "============================================================"
Write-Host ""

# ── List complaints WITHOUT closure ───────────────────────────────────────────
Write-Host "COMPLAINTS NEEDING CLOSURE UPDATE:"
Write-Host "------------------------------------------------------------"
foreach ($comp in ($openComplaints | Where-Object { -not $_.HasClosure })) {
    Write-Host "  $($comp.ComplaintNo) | Sheet: $($comp.Sheet) | Tentative: $($comp.TentativeDate)"
}
Write-Host ""

# ── List complaints WITH closure found ────────────────────────────────────────
if ($withClosure -gt 0) {
    Write-Host "COMPLAINTS WITH CLOSURE FOUND (already have matching email):"
    Write-Host "------------------------------------------------------------"
    foreach ($comp in ($openComplaints | Where-Object { $_.HasClosure })) {
        Write-Host "  $($comp.ComplaintNo) | $($comp.ClosureSubject)"
    }
}

Write-Host ""
Write-Host "============================================================"
Write-Host "DONE. No changes made to any files."
Write-Host "============================================================"
