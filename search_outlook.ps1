$outlook = New-Object -ComObject Outlook.Application
$namespace = $outlook.GetNamespace('MAPI')
$sentItems = $namespace.GetDefaultFolder(5)
Write-Host "Connected to Outlook. Searching Sent Items..."
$items = $sentItems.Items
$items.Sort('[ReceivedTime]', $true)
$searchTerm = 'SSFB_10019/53005'
$found = @()
for ($i = 1; $i -le $items.Count; $i++) {
    $item = $items.Item($i)
    if ($item.Subject -like "*$searchTerm*") {
        $found += $item
        Write-Host "FOUND:"
        Write-Host "  Subject: $($item.Subject)"
        Write-Host "  To: $($item.To)"
        Write-Host "  Date: $($item.SentOn)"
        Write-Host "  Body Preview: $($item.Body.Substring(0, [Math]::Min(500, $item.Body.Length)))"
        Write-Host "---"
    }
}
if ($found.Count -eq 0) {
    Write-Host "No matching email found with subject containing: $searchTerm"
}
Write-Host "Total sent items checked: $($items.Count)"
