$excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
$outlook = New-Object -ComObject Outlook.Application
$ns = $outlook.GetNamespace("MAPI")
$inbox = $ns.GetDefaultFolder(6)

$wb = $null
foreach ($w in $excel.Workbooks) {
    if ($w.Name -like "*COMPLAINTSQ1*") { $wb = $w; break }
}
if (-not $wb) { Write-Host "COMPLAINTSQ1 not found"; exit 1 }

$openList = @()

foreach ($ws in $wb.Worksheets) {
    $name = $ws.Name
    if ($name -in @("MissingSOLs","DuplicatesLog","ClosureLog")) { continue }

    $lastRow = $ws.UsedRange.Rows.Count
    if ($lastRow -lt 2) { continue }

    for ($r = 2; $r -le $lastRow; $r++) {
        $compNo = [string]$ws.Cells($r, 1).Text
        $status = [string]$ws.Cells($r, 15).Text
        $tentDate = [string]$ws.Cells($r, 10).Text

        if ($status.Trim().ToUpper() -eq "OPEN" -and $compNo.Trim() -ne "") {
            $openList += [PSCustomObject]@{
                Comp = $compNo.Trim()
                Sheet = $name
                Tent = $tentDate.Trim()
                HasClosure = $false
                ClosureSubj = ""
            }
        }
    }
}

Write-Host "OPEN complaints: $($openList.Count)"
Write-Host ""

if ($openList.Count -eq 0) {
    Write-Host "No OPEN complaints found in COMPLAINTSQ1."
    exit 0
}

Write-Host "Scanning Inbox (this may take a moment)..."
$items = $inbox.Items
$items.Sort("[ReceivedTime]", $true)
$total = $items.Count

foreach ($c in $openList) {
    $base = $c.Comp.Split("/")[0].Trim().ToUpper()
    for ($i = 1; $i -le $total; $i++) {
        try {
            $item = $items.Item($i)
            $subj = [string]$item.Subject
            $body = [string]$item.Body
            $sU = $subj.ToUpper()
            $bU = $body.ToUpper()
            if ($sU.Contains($base) -or $bU.Contains($base)) {
                $sL = $subj.ToLower()
                $bL = $body.ToLower()
                if ($sL.Contains("clos") -or $bL.Contains("clos") -or $sL.Contains("resolv") -or $bL.Contains("resolv")) {
                    $c.HasClosure = $true
                    $c.ClosureSubj = $subj.Substring(0, [Math]::Min(80, $subj.Length))
                    break
                }
            }
        } catch { continue }
    }
}

$closed = ($openList | Where-Object { $_.HasClosure }).Count
$open = ($openList | Where-Object { -not $_.HasClosure }).Count

Write-Host ""
Write-Host "============================================================"
Write-Host "COMPLAINT CLOSURE AUDIT"
Write-Host "============================================================"
Write-Host "Total OPEN:  $($openList.Count)"
Write-Host "Has closure: $closed"
Write-Host "Needs work:  $open"
Write-Host "============================================================"

if ($open -gt 0) {
    Write-Host ""
    Write-Host "NEEDS CLOSURE UPDATE:"
    foreach ($c in ($openList | Where-Object { -not $_.HasClosure })) {
        Write-Host "  $($c.Comp) | $($c.Sheet) | Tent: $($c.Tent)"
    }
}

if ($closed -gt 0) {
    Write-Host ""
    Write-Host "CLOSURE FOUND:"
    foreach ($c in ($openList | Where-Object { $_.HasClosure })) {
        Write-Host "  $($c.Comp) | $($c.ClosureSubj)"
    }
}
