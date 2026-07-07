$outlook = New-Object -ComObject Outlook.Application
$namespace = $outlook.GetNamespace('MAPI')
$sentItems = $namespace.GetDefaultFolder(5)
$items = $sentItems.Items
$items.Sort('[ReceivedTime]', $true)
$searchTerm = 'SSFB_10019/53005'
for ($i = 1; $i -le $items.Count; $i++) {
    $item = $items.Item($i)
    if ($item.Subject -like "*$searchTerm*") {
        Write-Host "========================================="
        Write-Host "Subject: $($item.Subject)"
        Write-Host "Sent On: $($item.SentOn)"
        Write-Host "To: $($item.To)"
        Write-Host "========================================="
        Write-Host "FULL BODY:"
        Write-Host $item.Body
        Write-Host "========================================="
        break
    }
}
