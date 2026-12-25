@echo off
setlocal enabledelayedexpansion
chcp 65001 >nul

echo ============================================================
echo   WinterFrames - Clean ^& Build C# Application (start.bat)
echo ============================================================

cd /d "%~dp0"

where dotnet >nul 2>&1
if errorlevel 1 (
    echo [ERROR] .NET 8 SDK not found!
    echo Please install .NET 8 SDK from: https://dotnet.microsoft.com/download/dotnet/8.0
    pause
    exit /b 1
)

echo.
echo [1/3] Deleting old compiled executable and build caches...
if exist "dist" rmdir /s /q "dist"
if exist "src\WinterFrames.App\bin" rmdir /s /q "src\WinterFrames.App\bin"
if exist "src\WinterFrames.App\obj" rmdir /s /q "src\WinterFrames.App\obj"

echo.
echo [2/3] Compiling fresh WinterFrames.exe (Release, win-x64)...
dotnet publish "src\WinterFrames.App\WinterFrames.App.csproj" -c Release -r win-x64 --self-contained false -o "dist"
if errorlevel 1 (
    echo.
    echo [ERROR] Build failed! See output above.
    pause
    exit /b 1
)

echo.
echo [3/3] Ensuring offline model directory exists...
if not exist "models\dinov2-large-reg" mkdir "models\dinov2-large-reg"

echo.
echo ============================================================
echo   BUILD SUCCEEDED: dist\WinterFrames.exe
echo   Double-click run.bat to launch WinterFrames!
echo   (If Python packages are not installed yet, run setup_python.bat once)
echo ============================================================
pause
