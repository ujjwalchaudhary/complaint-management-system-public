$excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
$wb = $null
foreach ($w in $excel.Workbooks) {
    if ($w.Name -like "*COMPLAINTSQ1*") { $wb = $w; break }
}
if (-not $wb) { Write-Host "COMPLAINTSQ1 not found"; exit 1 }

# ── Collect unclosed complaints ───────────────────────────────────────────────
$unclosed = @()
foreach ($ws in $wb.Worksheets) {
    $name = $ws.Name
    if ($name -in @("MissingSOLs","DuplicatesLog","ClosureLog")) { continue }
    $lastRow = $ws.UsedRange.Rows.Count
    if ($lastRow -lt 2) { continue }
    for ($r = 2; $r -le $lastRow; $r++) {
        $comp = [string]$ws.Cells($r, 1).Text.Trim()
        $status = [string]$ws.Cells($r, 15).Text.Trim()
        if ($status.ToUpper() -ne "CLOSED" -and $comp -ne "" -and $comp -ne "None") {
            $unclosed += [PSCustomObject]@{
                Comp=$comp; Bank=[string]$ws.Cells($r,2).Text.Trim()
                Sol=[string]$ws.Cells($r,3).Text.Trim()
                State=[string]$ws.Cells($r,4).Text.Trim()
                City=[string]$ws.Cells($r,5).Text.Trim()
                Mgr=[string]$ws.Cells($r,7).Text.Trim()
                Recv=[string]$ws.Cells($r,8).Text.Trim()
                Nature=[string]$ws.Cells($r,9).Text.Trim()
                Tent=[string]$ws.Cells($r,10).Text.Trim()
                Sheet=$name
            }
        }
    }
}

Write-Host "Unclosed: $($unclosed.Count)"

# ── Create new workbook ───────────────────────────────────────────────────────
$newWb = $excel.Workbooks.Add()
$rpt = $newWb.Sheets(1)
$rpt.Name = "Summary"

# ══════════════════════════════════════════════════════════════════════════════
# SUMMARY SHEET
# ══════════════════════════════════════════════════════════════════════════════

# Title
$rpt.Range("A1:G1").Merge()
$rpt.Cells(1,1).Value = "UNCLOSED COMPLAINTS SUMMARY REPORT"
$rpt.Cells(1,1).Font.Size = 16
$rpt.Cells(1,1).Font.Bold = $true
$rpt.Cells(1,1).HorizontalAlignment = -4108

$rpt.Range("A2:G2").Merge()
$rpt.Cells(2,1).Value = "Generated: $(Get-Date -Format 'dd-MMM-yyyy HH:mm')"
$rpt.Cells(2,1).Font.Size = 10
$rpt.Cells(2,1).Font.Color = 8421504
$rpt.Cells(2,1).HorizontalAlignment = -4108

# ── Section 1: Overall Stats ──────────────────────────────────────────────────
$rpt.Cells(4,1).Value = "OVERALL STATISTICS"
$rpt.Cells(4,1).Font.Size = 12
$rpt.Cells(4,1).Font.Bold = $true

$rpt.Cells(5,1).Value = "Total Unclosed Complaints:"
$rpt.Cells(5,2).Value = $unclosed.Count
$rpt.Cells(5,2).Font.Bold = $true
$rpt.Cells(5,2).Font.Color = 255

# ── Section 2: Bank-wise Breakdown ────────────────────────────────────────────
$rpt.Cells(7,1).Value = "BANK-WISE BREAKDOWN"
$rpt.Cells(7,1).Font.Size = 12
$rpt.Cells(7,1).Font.Bold = $true

# Headers
$rpt.Cells(8,1).Value = "S.No"
$rpt.Cells(8,2).Value = "Bank / Sheet"
$rpt.Cells(8,3).Value = "Unclosed Count"
$rpt.Cells(8,4).Value = "% of Total"
$rpt.Range("A8:D8").Font.Bold = $true
$rpt.Range("A8:D8").Interior.Color = 4472943
$rpt.Range("A8:D8").Font.Color = 16777215

# Group by sheet
$bankGroups = $unclosed | Group-Object Sheet | Sort-Object Count -Descending
$row = 9
$sn = 1
foreach ($g in $bankGroups) {
    $pct = [math]::Round(($g.Count / $unclosed.Count) * 100, 1)
    $rpt.Cells($row, 1).Value = $sn
    $rpt.Cells($row, 2).Value = $g.Name
    $rpt.Cells($row, 3).Value = $g.Count
    $rpt.Cells($row, 4).Value = "$pct%"
    $row++
    $sn++
}

# Total row
$rpt.Cells($row, 1).Value = ""
$rpt.Cells($row, 2).Value = "TOTAL"
$rpt.Cells($row, 2).Font.Bold = $true
$rpt.Cells($row, 3).Value = $unclosed.Count
$rpt.Cells($row, 3).Font.Bold = $true
$rpt.Cells($row, 4).Value = "100%"
$rpt.Range("A$($row):D$($row)").Interior.Color = 13421772

# ── Section 3: Tentative Date Breakdown ───────────────────────────────────────
$row += 2
$rpt.Cells($row, 1).Value = "TENTATIVE DATE BREAKDOWN"
$rpt.Cells($row, 1).Font.Size = 12
$rpt.Cells($row, 1).Font.Bold = $true
$row++

$rpt.Cells($row, 1).Value = "Category"
$rpt.Cells($row, 2).Value = "Count"
$rpt.Cells($row, 3).Value = "%"
$rpt.Range("A$($row):C$($row)").Font.Bold = $true
$rpt.Range("A$($row):C$($row)").Interior.Color = 4472943
$rpt.Range("A$($row):C$($row)").Font.Color = 16777215
$row++

$today = Get-Date
$overdue = 0
$dueToday = 0
$dueThisWeek = 0
$dueLater = 0

foreach ($c in $unclosed) {
    $tentStr = $c.Tent
    if ($tentStr) {
        $tentDt = $null
        foreach ($fmt in @("dd-MMM-yyyy","dd-MMM-yy","yyyy-MM-dd","dd/MM/yyyy")) {
            try { $tentDt = [datetime]::ParseExact($tentStr.Split(" ")[0], $fmt, $null); break } catch {}
        }
        if ($tentDt) {
            $daysDiff = ($tentDt - $today).Days
            if ($daysDiff -lt 0) { $overdue++ }
            elseif ($daysDiff -eq 0) { $dueToday++ }
            elseif ($daysDiff -le 7) { $dueThisWeek++ }
            else { $dueLater++ }
        } else {
            $dueLater++
        }
    } else {
        $dueLater++
    }
}

$rpt.Cells($row, 1).Value = "OVERDUE (past tentative)"
$rpt.Cells($row, 2).Value = $overdue
$rpt.Cells($row, 3).Value = "$([math]::Round(($overdue/$unclosed.Count)*100,1))%"
$rpt.Cells($row, 1).Interior.Color = 8421631  # Red
$row++

$rpt.Cells($row, 1).Value = "Due TODAY"
$rpt.Cells($row, 2).Value = $dueToday
$rpt.Cells($row, 3).Value = "$([math]::Round(($dueToday/$unclosed.Count)*100,1))%"
$rpt.Cells($row, 1).Interior.Color = 8454143  # Yellow
$row++

$rpt.Cells($row, 1).Value = "Due THIS WEEK (1-7 days)"
$rpt.Cells($row, 2).Value = $dueThisWeek
$rpt.Cells($row, 3).Value = "$([math]::Round(($dueThisWeek/$unclosed.Count)*100,1))%"
$rpt.Cells($row, 1).Interior.Color = 8454016  # Light green
$row++

$rpt.Cells($row, 1).Value = "Due LATER (8+ days)"
$rpt.Cells($row, 2).Value = $dueLater
$rpt.Cells($row, 3).Value = "$([math]::Round(($dueLater/$unclosed.Count)*100,1))%"
$row++

# ── Section 4: Top 10 Overdue ────────────────────────────────────────────────
$row += 2
$rpt.Cells($row, 1).Value = "TOP 10 OVERDUE COMPLAINTS"
$rpt.Cells($row, 1).Font.Size = 12
$rpt.Cells($row, 1).Font.Bold = $true
$row++

$rpt.Cells($row, 1).Value = "Complaint No"
$rpt.Cells($row, 2).Value = "Bank"
$rpt.Cells($row, 3).Value = "Tentative Date"
$rpt.Cells($row, 4).Value = "Days Overdue"
$rpt.Cells($row, 5).Value = "Manager"
$rpt.Range("A$($row):E$($row)").Font.Bold = $true
$rpt.Range("A$($row):E$($row)").Interior.Color = 4472943
$rpt.Range("A$($row):E$($row)").Font.Color = 16777215
$row++

$overdueList = @()
foreach ($c in $unclosed) {
    $tentStr = $c.Tent
    if ($tentStr) {
        $tentDt = $null
        foreach ($fmt in @("dd-MMM-yyyy","dd-MMM-yy","yyyy-MM-dd","dd/MM/yyyy")) {
            try { $tentDt = [datetime]::ParseExact($tentStr.Split(" ")[0], $fmt, $null); break } catch {}
        }
        if ($tentDt -and $tentDt -lt $today) {
            $daysOver = ($today - $tentDt).Days
            $overdueList += [PSCustomObject]@{
                Comp=$c.Comp; Bank=$c.Bank; Tent=$tentStr
                DaysOver=$daysOver; Mgr=$c.Mgr
            }
        }
    }
}

$top10 = $overdueList | Sort-Object DaysOver -Descending | Select-Object -First 10
foreach ($c in $top10) {
    $rpt.Cells($row, 1).Value = $c.Comp
    $rpt.Cells($row, 2).Value = $c.Bank
    $rpt.Cells($row, 3).Value = $c.Tent
    $rpt.Cells($row, 4).Value = $c.DaysOver
    $rpt.Cells($row, 5).Value = $c.Mgr
    $rpt.Range("A$($row):E$($row)").Interior.Color = 8421631
    $row++
}

# ── Column widths for Summary ─────────────────────────────────────────────────
$rpt.Columns(1).ColumnWidth = 32
$rpt.Columns(2).ColumnWidth = 30
$rpt.Columns(3).ColumnWidth = 18
$rpt.Columns(4).ColumnWidth = 14
$rpt.Columns(5).ColumnWidth = 25

# ══════════════════════════════════════════════════════════════════════════════
# DATA SHEET
# ══════════════════════════════════════════════════════════════════════════════
$dataWs = $newWb.Worksheets.Add()
$dataWs.Name = "Unclosed Complaints"

# Headers
$headers = @("S.No","Complaint No","Bank","Sol ID","State","City","Manager","Received Date","Nature of Fault","Tentative Date","Sheet")
for ($i = 0; $i -lt $headers.Count; $i++) {
    $dataWs.Cells(1, $i+1).Value = $headers[$i]
}
$dataWs.Range("A1:K1").Font.Bold = $true
$dataWs.Range("A1:K1").Interior.Color = 4472943
$dataWs.Range("A1:K1").Font.Color = 16777215

# Data rows
$dataRow = 2
$sn = 1
foreach ($c in $unclosed) {
    $dataWs.Cells($dataRow, 1).Value = $sn
    $dataWs.Cells($dataRow, 2).Value = $c.Comp
    $dataWs.Cells($dataRow, 3).Value = $c.Bank
    $dataWs.Cells($dataRow, 4).Value = $c.Sol
    $dataWs.Cells($dataRow, 5).Value = $c.State
    $dataWs.Cells($dataRow, 6).Value = $c.City
    $dataWs.Cells($dataRow, 7).Value = $c.Mgr
    $dataWs.Cells($dataRow, 8).Value = $c.Recv
    $dataWs.Cells($dataRow, 9).Value = $c.Nature
    $dataWs.Cells($dataRow, 10).Value = $c.Tent
    $dataWs.Cells($dataRow, 11).Value = $c.Sheet
    $dataRow++
    $sn++
}

# Column widths
$widths = @(6, 28, 30, 12, 18, 18, 20, 16, 35, 16, 12)
for ($i = 0; $i -lt $widths.Count; $i++) {
    $dataWs.Columns($i+1).ColumnWidth = $widths[$i]
}

$dataWs.Range("A2").Select()
$excel.ActiveWindow.FreezePanes = $true
$dataWs.Range("A1:K$($dataRow-1)").AutoFilter(1)

# ── Save ──────────────────────────────────────────────────────────────────────
$reportDir = "C:\mimo\reports"
if (-not (Test-Path $reportDir)) { New-Item -ItemType Directory -Path $reportDir | Out-Null }
$reportPath = "$reportDir\Unclosed_Complaints_$(Get-Date -Format 'yyyyMMdd_HHmm').xlsx"
$newWb.SaveAs($reportPath, 51)

Write-Host ""
Write-Host "============================================================"
Write-Host "REPORT SAVED: $reportPath"
Write-Host "============================================================"
Write-Host "Sheets: Summary + Unclosed Complaints"
Write-Host "Total unclosed: $($unclosed.Count)"
Write-Host "Overdue: $overdue | Due Today: $dueToday | This Week: $dueThisWeek | Later: $dueLater"
Write-Host "============================================================"
