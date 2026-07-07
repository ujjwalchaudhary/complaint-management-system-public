$excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
$wb = $null
foreach ($w in $excel.Workbooks) {
    if ($w.Name -like "*COMPLAINTSQ1*") { $wb = $w; break }
}

# Find all complaints with BLANK status (not CLOSED) across all sheets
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
        $recvDate = [string]$ws.Cells($r, 8).Text.Trim()

        # If status is NOT "CLOSED" and complaint number exists, it's potentially open
        if ($status.ToUpper() -ne "CLOSED" -and $comp -ne "" -and $comp -ne "None") {
            $unclosed += [PSCustomObject]@{
                Comp = $comp
                Sheet = $name
                Status = $status
                RecvDate = $recvDate
                TentDate = $tentDate
                Row = $r
            }
        }
    }
}

Write-Host "Complaints WITHOUT CLOSED status: $($unclosed.Count)"
Write-Host ""

# Show first 20
$show = [Math]::Min(20, $unclosed.Count)
for ($i = 0; $i -lt $show; $i++) {
    $c = $unclosed[$i]
    Write-Host "  $($c.Comp) | Status='$($c.Status)' | Sheet=$($c.Sheet) | Row=$($c.Row)"
}

if ($unclosed.Count -gt 20) {
    Write-Host "  ... and $($unclosed.Count - 20) more"
}
