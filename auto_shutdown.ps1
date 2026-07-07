# ══════════════════════════════════════════════════════════════════════════════
# auto_shutdown.ps1 — Auto close CMD and MiMo Code at scheduled time
# Usage: Run this script, it will close everything at 16:00
# ══════════════════════════════════════════════════════════════════════════════

param(
    [string]$ShutdownTime = "18:05",
    [int]$CheckIntervalSeconds = 30
)

$shutdownDateTime = Get-Date -Date "$((Get-Date).ToString('yyyy-MM-dd')) $ShutdownTime"

Write-Host "============================================================"
Write-Host "AUTO SHUTDOWN SCHEDULER"
Write-Host "============================================================"
Write-Host "Shutdown Time: $($shutdownDateTime.ToString('dd-MMM-yyyy HH:mm'))"
Write-Host "Current Time:  $(Get-Date -Format 'dd-MMM-yyyy HH:mm:ss')"
Write-Host "Check Interval: $CheckIntervalSeconds seconds"
Write-Host "============================================================"
Write-Host ""

if ((Get-Date) -ge $shutdownDateTime) {
    Write-Host "ERROR: Shutdown time has already passed today."
    Write-Host "Please run again tomorrow or specify a future time."
    exit 1
}

$remaining = $shutdownDateTime - (Get-Date)
Write-Host "Time remaining: $([math]::Floor($remaining.TotalHours))h $($remaining.Minutes)m"
Write-Host ""
Write-Host "Waiting... (Press Ctrl+C to cancel)"
Write-Host ""

# ── Main loop ─────────────────────────────────────────────────────────────────
while ($true) {
    $now = Get-Date

    if ($now -ge $shutdownDateTime) {
        Write-Host ""
        Write-Host "============================================================"
        Write-Host "SHUTDOWN TIME REACHED: $($now.ToString('HH:mm:ss'))"
        Write-Host "============================================================"

        # ── Step 1: Close CMD windows (main.py) ──────────────────────────────
        Write-Host ""
        Write-Host "[Step 1] Closing CMD windows..."
        $cmdProcesses = Get-Process cmd -ErrorAction SilentlyContinue
        foreach ($proc in $cmdProcesses) {
            $title = $proc.MainWindowTitle
            if ($title -like "*main.py*" -or $title -like "*python*") {
                Write-Host "  Killing CMD: PID $($proc.Id) - $title"
                Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
            }
        }

        # Also kill Python processes running main.py
        Write-Host "  Killing Python processes..."
        Get-Process python* -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue

        Start-Sleep -Seconds 2

        # ── Step 2: Close old CMD windows ────────────────────────────────────
        Write-Host ""
        Write-Host "[Step 2] Closing old CMD windows..."
        Get-Process cmd -ErrorAction SilentlyContinue | Where-Object {
            $_.Id -ne $PID  # Don't kill ourselves yet
        } | ForEach-Object {
            Write-Host "  Killing CMD: PID $($_.Id)"
            Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue
        }

        Start-Sleep -Seconds 2

        # ── Step 3: Log shutdown ─────────────────────────────────────────────
        $logFile = "C:\mimo\shutdown_log.txt"
        $logEntry = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] Auto-shutdown executed"
        Add-Content -Path $logFile -Value $logEntry
        Write-Host ""
        Write-Host "[Log] Shutdown recorded to: $logFile"

        # ── Step 4: Close MiMo Code (delayed) ────────────────────────────────
        Write-Host ""
        Write-Host "[Step 3] Closing MiMo Code in 5 seconds..."
        Write-Host "  (Save any work now!)"
        Start-Sleep -Seconds 5

        # Kill MiMo processes
        Get-Process mimo -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
        Get-Process node -ErrorAction SilentlyContinue | Where-Object {
            $_.MainWindowTitle -like "*mimo*" -or $_.ProcessName -like "*mimo*"
        } | Stop-Process -Force -ErrorAction SilentlyContinue

        Write-Host ""
        Write-Host "============================================================"
        Write-Host "ALL PROCESSES CLOSED. GOODBYE!"
        Write-Host "============================================================"

        break
    }

    # Show countdown every minute
    $remaining = $shutdownDateTime - $now
    $mins = [math]::Floor($remaining.TotalMinutes)

    if ($mins -le 10 -and $remaining.Seconds -lt $CheckIntervalSeconds) {
        Write-Host "  [$($now.ToString('HH:mm:ss'))] $($mins) minutes remaining..."
    }

    Start-Sleep -Seconds $CheckIntervalSeconds
}
