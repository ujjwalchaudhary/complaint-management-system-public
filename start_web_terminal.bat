@echo off
echo ============================================
echo   Starting Web Terminal + ngrok tunnel
echo ============================================
echo.

REM Start web terminal in background
start /B python C:\mimo\web_terminal.py
timeout /t 3 /nobreak >nul

REM Check if port 8765 is listening
netstat -an | findstr ":8765" >nul
if %errorlevel% neq 0 (
    echo ERROR: Web terminal failed to start on port 8765
    pause
    exit /b 1
)
echo Web terminal running on port 8765

REM Start ngrok
echo Starting ngrok tunnel...
C:\mimo\ngrok.exe http 8765 --authtoken 3FqyZoThqeDElJdg3CG859Abp68_4VcrpKkrAF5HR4v9ci7nK

pause
