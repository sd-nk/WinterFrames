@echo off
setlocal enabledelayedexpansion
chcp 65001 >nul

cd /d "%~dp0"

echo ============================================================
echo   WinterFrames - Python ^& GPU Environment Setup (.venv)
echo ============================================================

where python >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python 3.10+ not found on PATH.
    pause
    exit /b 1
)

if not exist ".venv" (
    echo [1/3] Creating virtual environment in .venv ...
    python -m venv .venv
)

call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip

echo.
echo [2/3] Checking for NVIDIA GPU (RTX 5090 / RTX 3070 / CUDA)...
nvidia-smi >nul 2>&1
if errorlevel 1 (
    echo   No NVIDIA GPU detected. Installing standard CPU PyTorch...
    pip install --upgrade torch torchvision
) else (
    for /f "delims=" %%G in ('nvidia-smi --query-gpu=name --format=csv,noheader') do set "GPU_NAME=%%G"
    echo   NVIDIA GPU detected: !GPU_NAME!
    echo   Installing CUDA 12.8 PyTorch (supports RTX 5090 Blackwell ^& RTX 3070 Ampere)...
    pip install --upgrade --force-reinstall torch torchvision --index-url https://download.pytorch.org/whl/cu128
    if errorlevel 1 (
        echo   CUDA 12.8 wheel unavailable for this Python version; trying CUDA 12.4...
        pip install --upgrade --force-reinstall torch torchvision --index-url https://download.pytorch.org/whl/cu124
    )
)

echo.
echo [3/3] Installing transformers, safetensors, openpyxl, pywin32, and image libs...
pip install -r python\requirements.txt

echo.
echo Verifying PyTorch GPU status:
python -c "import torch; print('  PyTorch:', torch.__version__, '| CUDA available:', torch.cuda.is_available(), '| GPU:', torch.cuda.get_device_name(0) if torch.cuda.is_available() else 'CPU')"

echo.
echo ============================================================
echo   Setup complete!
echo   Place offline DINOv2 files (model.safetensors, config.json,
echo   preprocessor_config.json) inside: models\dinov2-large-reg\
echo ============================================================
pause
