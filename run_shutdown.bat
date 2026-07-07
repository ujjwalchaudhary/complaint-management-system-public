@echo off
echo ============================================================
echo AUTO SHUTDOWN SCHEDULER
echo ============================================================
echo This will close CMD windows and MiMo Code at 16:00
echo Press Ctrl+C to cancel
echo ============================================================
echo.
powershell -ExecutionPolicy Bypass -File "C:\mimo\auto_shutdown.ps1" -ShutdownTime "16:00"
pause
