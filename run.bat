@echo off
setlocal
chcp 65001 >nul

cd /d "%~dp0"

if not exist "dist\WinterFrames.exe" (
    echo [INFO] dist\WinterFrames.exe not found. Building it now via start.bat...
    call "%~dp0start.bat"
    if not exist "dist\WinterFrames.exe" exit /b 1
)

start "" "%~dp0dist\WinterFrames.exe"
