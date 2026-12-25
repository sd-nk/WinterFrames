@echo off
setlocal
chcp 65001 >nul

cd /d "%~dp0"

echo ============================================================
echo   WinterFrames - Python and GPU Environment Setup
echo ============================================================

where python >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python 3.10+ not found on PATH.
    pause
    exit /b 1
)

if not exist "proxy.txt" (
    if exist "proxy.txt.example" (
        copy /y "proxy.txt.example" "proxy.txt" >nul
        echo [INFO] Created proxy.txt from proxy.txt.example.
        echo        If you are behind a corporate proxy, edit proxy.txt first, then re-run setup_python.bat.
    )
)

if not exist ".venv\Scripts\python.exe" (
    echo Creating virtual environment in .venv ...
    python -m venv .venv
    if errorlevel 1 (
        echo [ERROR] Failed to create .venv!
        pause
        exit /b 1
    )
)

"%~dp0.venv\Scripts\python.exe" "%~dp0python\setup_env.py"
pause
