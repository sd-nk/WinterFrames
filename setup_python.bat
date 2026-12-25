@echo off
setlocal enabledelayedexpansion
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

if not exist ".venv\Scripts\python.exe" (
    echo [1/3] Creating virtual environment in .venv ...
    python -m venv .venv
    if errorlevel 1 (
        echo [ERROR] Failed to create .venv!
        pause
        exit /b 1
    )
)

set "VENV_PY=%~dp0.venv\Scripts\python.exe"
"%VENV_PY%" -m pip install --upgrade pip

echo.
echo [2/3] Checking for NVIDIA GPU...
nvidia-smi >nul 2>&1
if errorlevel 1 goto :install_cpu

for /f "delims=" %%G in ('nvidia-smi --query-gpu=name --format=csv,noheader') do set "GPU_NAME=%%G"
echo   NVIDIA GPU detected: !GPU_NAME!
echo   Installing CUDA 12.8 PyTorch for RTX 5090 / RTX 3070...
"%VENV_PY%" -m pip install --upgrade --force-reinstall torch torchvision --index-url https://download.pytorch.org/whl/cu128
if not errorlevel 1 goto :install_deps

echo   CUDA 12.8 wheel unavailable for this Python version; trying CUDA 12.4...
"%VENV_PY%" -m pip install --upgrade --force-reinstall torch torchvision --index-url https://download.pytorch.org/whl/cu124
if not errorlevel 1 goto :install_deps

:install_cpu
echo   Installing CPU PyTorch...
"%VENV_PY%" -m pip install --upgrade torch torchvision

:install_deps
echo.
echo [3/3] Installing transformers, safetensors, openpyxl, pywin32, and image libs...
"%VENV_PY%" -m pip install -r python\requirements.txt

echo.
echo Verifying PyTorch GPU status:
"%VENV_PY%" -c "import torch; print('  PyTorch:', torch.__version__, '| CUDA:', torch.cuda.is_available(), '| GPU:', torch.cuda.get_device_name(0) if torch.cuda.is_available() else 'CPU')"

echo.
echo ============================================================
echo   Setup complete! Now run run.bat!
echo ============================================================
pause
