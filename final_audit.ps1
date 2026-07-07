$excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
$outlook = New-Object -ComObject Outlook.Application
$ns = $outlook.GetNamespace("MAPI")
$inbox = $ns.GetDefaultFolder(6)

$wb = $null
foreach ($w in $excel.Workbooks) {
    if ($w.Name -like "*COMPLAINTSQ1*") { $wb = $w; break }
}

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
Write-Host "Scanning Outlook Inbox..."
$items = $inbox.Items
$items.Sort("[ReceivedTime]", $true)
$total = $items.Count
$checked = 0

foreach ($c in $unclosed) {
    $base = $c.Comp.Split("/")[0].Trim().ToUpper()
    for ($i = 1; $i -le $total; $i++) {
        try {
            $item = $items.Item($i)
            $subj = [string]$item.Subject
            $body = [string]$item.Body
            if ($subj.ToUpper().Contains($base) -or $body.ToUpper().Contains($base)) {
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
    $checked++
    if ($checked % 50 -eq 0) { Write-Host "  Checked $checked / $($unclosed.Count)..." }
}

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
    Write-Host "COMPLAINTS WITHOUT CLOSURE IN INBOX:"
    foreach ($c in ($unclosed | Where-Object { -not $_.HasClosure })) {
        Write-Host "  $($c.Comp) | $($c.Sheet) | Tent: $($c.Tent)"
    }
}

if ($withClosure -gt 0) {
    Write-Host ""
    Write-Host "COMPLAINTS WITH CLOSURE FOUND:"
    foreach ($c in ($unclosed | Where-Object { $_.HasClosure })) {
        Write-Host "  $($c.Comp) | $($c.ClosureSubj)"
    }
}
