# ══════════════════════════════════════════════════════════════════════════════
# schedule_shutdown.ps1 — Create Windows Task Scheduler job for auto-shutdown
# Run this ONCE to schedule daily shutdown at 16:00
# ══════════════════════════════════════════════════════════════════════════════

param(
    [string]$ShutdownTime = "16:00",
    [string]$TaskName = "ANG_AutoShutdown"
)

$scriptPath = "C:\mimo\auto_shutdown.ps1"

# Create the action
$action = New-ScheduledTaskAction `
    -Execute "powershell.exe" `
    -Argument "-ExecutionPolicy Bypass -File `"$scriptPath`" -ShutdownTime `"$ShutdownTime`"" `
    -WorkingDirectory "C:\mimo"

# Create trigger - daily at specified time
$trigger = New-ScheduledTaskTrigger `
    -Daily `
    -At $ShutdownTime

# Create settings
$settings = New-ScheduledTaskSettingsSet `
    -StartWhenAvailable `
    -DontStopOnIdleEnd `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries

# Register the task
try {
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
    Register-ScheduledTask `
        -TaskName $TaskName `
        -Action $action `
        -Trigger $trigger `
        -Settings $settings `
        -Description "Auto-shutdown CMD and MiMo Code daily at $ShutdownTime" `
        -Force

    Write-Host "============================================================"
    Write-Host "TASK SCHEDULED SUCCESSFULLY!"
    Write-Host "============================================================"
    Write-Host "Task Name: $TaskName"
    Write-Host "Run Time:  Daily at $ShutdownTime"
    Write-Host "Script:    $scriptPath"
    Write-Host ""
    Write-Host "To verify: Get-ScheduledTask -TaskName '$TaskName'"
    Write-Host "To remove: Unregister-ScheduledTask -TaskName '$TaskName'"
    Write-Host "============================================================"
} catch {
    Write-Host "ERROR: $($_.Exception.Message)"
}
