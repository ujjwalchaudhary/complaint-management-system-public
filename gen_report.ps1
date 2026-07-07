$excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
$wb = $null
foreach ($w in $excel.Workbooks) {
    if ($w.Name -like "*COMPLAINTSQ1*") { $wb = $w; break }
}
if (-not $wb) { Write-Host "COMPLAINTSQ1 not found"; exit 1 }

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
            $bank = [string]$ws.Cells($r, 2).Text.Trim()
            $sol = [string]$ws.Cells($r, 3).Text.Trim()
            $state = [string]$ws.Cells($r, 4).Text.Trim()
            $city = [string]$ws.Cells($r, 5).Text.Trim()
            $addr = [string]$ws.Cells($r, 6).Text.Trim()
            $mgr = [string]$ws.Cells($r, 7).Text.Trim()
            $recv = [string]$ws.Cells($r, 8).Text.Trim()
            $nature = [string]$ws.Cells($r, 9).Text.Trim()
            $tent = [string]$ws.Cells($r, 10).Text.Trim()

            $unclosed += [PSCustomObject]@{
                Comp=$comp; Bank=$bank; Sol=$sol; State=$state
                City=$city; Addr=$addr; Mgr=$mgr; Recv=$recv
                Nature=$nature; Tent=$tent; Sheet=$name
            }
        }
    }
}

Write-Host "Unclosed: $($unclosed.Count)"

# Create new workbook
$newWb = $excel.Workbooks.Add()
$rpt = $newWb.Sheets(1)
$rpt.Name = "Unclosed Complaints"

# Title
$rpt.Range("A1:L1").Merge()
$rpt.Cells(1,1).Value = "UNCLOSED COMPLAINTS REPORT - $(Get-Date -Format 'dd-MMM-yyyy HH:mm')"
$rpt.Cells(1,1).Font.Size = 14
$rpt.Cells(1,1).Font.Bold = $true
$rpt.Cells(1,1).HorizontalAlignment = -4108

$rpt.Range("A2:L2").Merge()
$rpt.Cells(2,1).Value = "Total: $($unclosed.Count) complaints need closure update"
$rpt.Cells(2,1).Font.Size = 11
$rpt.Cells(2,1).Font.Color = 255
$rpt.Cells(2,1).HorizontalAlignment = -4108

# Headers
$headers = @("S.No","Complaint No","Bank","Sol ID","State","City","Manager","Received Date","Nature of Fault","Tentative Date","Sheet")
for ($i = 0; $i -lt $headers.Count; $i++) {
    $rpt.Cells(4, $i+1).Value = $headers[$i]
}
$rpt.Range("A4:L4").Font.Bold = $true
$rpt.Range("A4:L4").Interior.Color = 4472943
$rpt.Range("A4:L4").Font.Color = 16777215

# Data
$row = 5
foreach ($c in $unclosed) {
    $rpt.Cells($row, 1).Value = ($row - 4)
    $rpt.Cells($row, 2).Value = $c.Comp
    $rpt.Cells($row, 3).Value = $c.Bank
    $rpt.Cells($row, 4).Value = $c.Sol
    $rpt.Cells($row, 5).Value = $c.State
    $rpt.Cells($row, 6).Value = $c.City
    $rpt.Cells($row, 7).Value = $c.Mgr
    $rpt.Cells($row, 8).Value = $c.Recv
    $rpt.Cells($row, 9).Value = $c.Nature
    $rpt.Cells($row, 10).Value = $c.Tent
    $rpt.Cells($row, 11).Value = $c.Sheet
    $row++
}

# Column widths
$widths = @(6, 28, 30, 12, 18, 18, 20, 16, 35, 16, 12)
for ($i = 0; $i -lt $widths.Count; $i++) {
    $rpt.Columns($i+1).ColumnWidth = $widths[$i]
}

# Freeze panes
$rpt.Range("A5").Select()
$excel.ActiveWindow.FreezePanes = $true

# Auto filter
$rpt.Range("A4:K$($row-1)").AutoFilter(1)

# Save
$reportDir = "C:\mimo\reports"
if (-not (Test-Path $reportDir)) { New-Item -ItemType Directory -Path $reportDir | Out-Null }
$reportPath = "$reportDir\Unclosed_Complaints_$(Get-Date -Format 'yyyyMMdd_HHmm').xlsx"
$newWb.SaveAs($reportPath, 51)

Write-Host ""
Write-Host "============================================================"
Write-Host "REPORT SAVED: $reportPath"
Write-Host "Total unclosed complaints: $($unclosed.Count)"
Write-Host "============================================================"
