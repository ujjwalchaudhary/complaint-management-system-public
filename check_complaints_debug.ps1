# Debug: Check what's in the complaint sheets
$excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
$wb = $null
foreach ($w in $excel.Workbooks) {
    if ($w.Name -like "*COMPLAINTSQ1*") {
        $wb = $w
        break
    }
}
if (-not $wb) {
    Write-Host "COMPLAINTSQ1 not found. Checking all open workbooks:"
    foreach ($w in $excel.Workbooks) { Write-Host "  $($w.Name)" }
    exit 1
}

Write-Host "Workbook: $($wb.Name)"
Write-Host ""

foreach ($ws in $wb.Worksheets) {
    $sheetName = $ws.Name
    if ($sheetName -in @("MissingSOLs", "DuplicatesLog", "ClosureLog")) { continue }

    $lastRow = $ws.Cells($ws.Rows.Count, 1).End(-4162).Row
    Write-Host "Sheet: $sheetName | Rows: $lastRow"

    if ($lastRow -ge 2) {
        # Read header row
        $headers = @()
        for ($c = 1; $c -le 15; $c++) {
            $h = [string]$ws.Cells(1, $c).Value
            $headers += "Col$c=$h"
        }
        Write-Host "  Headers: $($headers -join ' | ')"

        # Show first 3 data rows
        for ($r = 2; $r -le [Math]::Min(4, $lastRow); $r++) {
            $comp = [string]$ws.Cells($r, 1).Value
            $status = [string]$ws.Cells($r, 11).Value
            Write-Host "  Row $r : Comp=$comp | Status(11)=$status"
        }
    }
    Write-Host ""
}
