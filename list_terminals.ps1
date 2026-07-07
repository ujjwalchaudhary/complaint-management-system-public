Get-Process | Where-Object {
    $_.ProcessName -like '*cmd*' -or
    $_.ProcessName -like '*powershell*' -or
    $_.ProcessName -like '*terminal*' -or
    $_.ProcessName -like '*mimo*' -or
    $_.ProcessName -like '*node*'
} | Select-Object Id, ProcessName, MainWindowTitle, StartTime | Format-Table -AutoSize
