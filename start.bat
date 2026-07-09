@echo off
setlocal enabledelayedexpansion

echo Cleaning up existing instances on port 5000...
for /f "tokens=5" %%a in ('netstat -aon ^| findstr :5000') do (
    taskkill /F /PID %%a >nul 2>&1
)

echo Starting Flask Application...
start "" "%~dp0env\python.exe" app.py

echo Launching Workbench in Browser...
timeout /t 2 >nul
start "" "http://127.0.0.1:5000/login"
