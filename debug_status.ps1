$excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
$wb = $null
foreach ($w in $excel.Workbooks) {
    if ($w.Name -like "*COMPLAINTSQ1*") { $wb = $w; break }
}

# Check SSFB sheet
$ws = $wb.Sheets("SSFB")
$lastRow = $ws.UsedRange.Rows.Count
Write-Host "SSFB sheet - last row: $lastRow"

# Show last 5 rows with all column values
for ($r = [Math]::Max(2, $lastRow - 4); $r -le $lastRow; $r++) {
    $comp = $ws.Cells($r, 1).Text
    $status = $ws.Cells($r, 15).Text
    $closeDate = $ws.Cells($r, 13).Text
    Write-Host "Row $r : Comp='$comp' | Status(15)='$status' | CloseDate(13)='$closeDate'"
}

# Also check first 3 rows
Write-Host ""
Write-Host "First 3 rows:"
for ($r = 2; $r -le 4; $r++) {
    $comp = $ws.Cells($r, 1).Text
    $status = $ws.Cells($r, 15).Text
    Write-Host "Row $r : Comp='$comp' | Status(15)='$status'"
}

# Count OPEN vs CLOSED
$openCount = 0
$closedCount = 0
$otherCount = 0
for ($r = 2; $r -le $lastRow; $r++) {
    $s = [string]$ws.Cells($r, 15).Text.Trim().ToUpper()
    if ($s -eq "OPEN") { $openCount++ }
    elseif ($s -eq "CLOSED") { $closedCount++ }
    else { $otherCount++ }
}
Write-Host ""
Write-Host "SSFB Status Counts: OPEN=$openCount | CLOSED=$closedCount | Other=$otherCount"

# Check ICICI too
$ws2 = $wb.Sheets("ICICI")
$lastRow2 = $ws2.UsedRange.Rows.Count
$open2 = 0; $closed2 = 0
for ($r = 2; $r -le $lastRow2; $r++) {
    $s = [string]$ws2.Cells($r, 15).Text.Trim().ToUpper()
    if ($s -eq "OPEN") { $open2++ }
    elseif ($s -eq "CLOSED") { $closed2++ }
}
Write-Host "ICICI Status Counts: OPEN=$open2 | CLOSED=$closed2 (total rows: $lastRow2)"
