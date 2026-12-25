@echo off
setlocal
chcp 65001 >nul

cd /d "%~dp0"

echo ============================================================
echo   WinterFrames - Python Environment Setup (.venv)
echo ============================================================

where python >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python 3.10+ not found on PATH.
    pause
    exit /b 1
)

if not exist ".venv" (
    echo Creating virtual environment in .venv ...
    python -m venv .venv
)

call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip
pip install -r python\requirements.txt

echo.
echo ============================================================
echo   Python setup complete!
echo   GPU Acceleration Tip:
echo     - RTX 5090 (CUDA 12.8): pip install --upgrade torch torchvision --index-url https://download.pytorch.org/whl/cu128
echo     - RTX 3070 (CUDA 12.4): pip install --upgrade torch torchvision --index-url https://download.pytorch.org/whl/cu124
echo   Offline Model Folder:
echo     Place model.safetensors, config.json, preprocessor_config.json into:
echo     models\dinov2-large-reg\
echo ============================================================
pause
