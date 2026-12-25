"""
WinterFrames - Python & CUDA GPU Setup Helper
Reads optional proxy.txt (automatically URL-encoding special characters such as #, @, %, !),
detects NVIDIA GPUs (RTX 5090 / RTX 3070), installs CUDA 12.8 PyTorch, and installs requirements.txt.
"""
from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path
from urllib.parse import quote

REPO_ROOT = Path(__file__).resolve().parent.parent
PROXY_FILE = REPO_ROOT / "proxy.txt"
REQ_FILE = REPO_ROOT / "python" / "requirements.txt"

TRUSTED_HOSTS = [
    "--trusted-host", "pypi.org",
    "--trusted-host", "pypi.python.org",
    "--trusted-host", "files.pythonhosted.org",
    "--trusted-host", "download.pytorch.org",
]


def load_proxy_env() -> dict[str, str]:
    env = os.environ.copy()
    if not PROXY_FILE.is_file():
        print("[Proxy] No proxy.txt found — using direct connection (or system env proxy).")
        return env

    cfg: dict[str, str] = {}
    for raw_line in PROXY_FILE.read_text(encoding="utf-8", errors="replace").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, val = line.split("=", 1)
        cfg[key.strip().upper()] = val.strip()

    host = cfg.get("HOST", "")
    port = cfg.get("PORT", "")
    user = cfg.get("USER", "")
    password = cfg.get("PASSWORD", "")

    if not host:
        print("[Proxy] proxy.txt has empty HOST — using direct connection.")
        return env

    # Strip http:// or https:// if user included it in HOST
    scheme = "http"
    for prefix in ("http://", "https://"):
        if host.lower().startswith(prefix):
            scheme = prefix.split("://")[0]
            host = host[len(prefix):]
            break

    host_port = f"{host}:{port}" if (port and ":" not in host) else host
    if user:
        enc_user = quote(user, safe="")
        enc_pass = quote(password, safe="")
        proxy_url = f"{scheme}://{enc_user}:{enc_pass}@{host_port}"
        print(f"[Proxy] Loaded proxy.txt -> {scheme}://{user}:***@{host_port} (special chars auto-encoded)")
    else:
        proxy_url = f"{scheme}://{host_port}"
        print(f"[Proxy] Loaded proxy.txt -> {proxy_url}")

    env["HTTP_PROXY"] = proxy_url
    env["HTTPS_PROXY"] = proxy_url
    env["http_proxy"] = proxy_url
    env["https_proxy"] = proxy_url
    return env


def detect_nvidia_gpu() -> str:
    try:
        res = subprocess.run(
            ["nvidia-smi", "--query-gpu=name", "--format=csv,noheader"],
            capture_output=True,
            text=True,
            timeout=5,
        )
        if res.returncode == 0 and res.stdout.strip():
            return res.stdout.strip().splitlines()[0].strip()
    except Exception:
        pass
    return ""


def run_pip(args: list[str], env: dict[str, str]) -> int:
    cmd = [sys.executable, "-m", "pip"] + args + TRUSTED_HOSTS
    print("  >", " ".join(cmd))
    res = subprocess.run(cmd, env=env)
    return res.returncode


WHEELS_DIR = REPO_ROOT / "wheels"


def main() -> int:
    # Offline mode: if user placed downloaded .whl files in WinterFrames/wheels/, install them offline!
    if WHEELS_DIR.is_dir():
        whl_files = sorted(WHEELS_DIR.glob("*.whl"))
        if whl_files:
            print(f"\n[Offline Mode] Found {len(whl_files)} wheel(s) in: {WHEELS_DIR}")
            for w in whl_files:
                print(f"  - {w.name}")
            cmd = [
                sys.executable, "-m", "pip", "install",
                "--upgrade", "--force-reinstall", "--no-deps",
            ] + [str(w) for w in whl_files]
            print("  >", " ".join(cmd))
            rc = subprocess.run(cmd).returncode
            if rc != 0:
                print("[ERROR] Offline wheel installation failed.")
                return rc

            # Also try installing any missing dependencies from wheels/ if present
            subprocess.run([
                sys.executable, "-m", "pip", "install",
                "--no-index", "--find-links", str(WHEELS_DIR),
                "-r", str(REQ_FILE),
            ])

            print("\nVerifying PyTorch & GPU status:")
            try:
                import torch  # type: ignore
                cuda_ok = torch.cuda.is_available()
                gpu = torch.cuda.get_device_name(0) if cuda_ok else "CPU"
                print(f"  PyTorch: {torch.__version__} | CUDA: {cuda_ok} | Device: {gpu}")
            except Exception as exc:
                print(f"  Verification warning: {exc}")
            print("\n============================================================")
            print("  Offline wheel install complete! Run run.bat now.")
            print("============================================================")
            return 0

    env = load_proxy_env()

    print("\n[1/3] Upgrading pip...")
    run_pip(["install", "--upgrade", "pip"], env)

    print("\n[2/3] Checking for NVIDIA GPU...")
    gpu_name = detect_nvidia_gpu()
    if gpu_name:
        print(f"  NVIDIA GPU detected: {gpu_name}")
        print("  Installing CUDA 12.8 PyTorch (supports RTX 5090 & RTX 3070)...")
        rc = run_pip(
            ["install", "--upgrade", "--force-reinstall", "torch", "torchvision",
             "--index-url", "https://download.pytorch.org/whl/cu128"],
            env,
        )
        if rc != 0:
            print("  CUDA 12.8 install failed; trying CUDA 12.4...")
            rc = run_pip(
                ["install", "--upgrade", "--force-reinstall", "torch", "torchvision",
                 "--index-url", "https://download.pytorch.org/whl/cu124"],
                env,
            )
        if rc != 0:
            print("[ERROR] Could not download CUDA PyTorch. Drop .whl files into WinterFrames\\wheels\\ and re-run setup_python.bat.")
            return rc
    else:
        print("  No NVIDIA GPU detected — installing CPU PyTorch...")
        rc = run_pip(["install", "--upgrade", "torch", "torchvision"], env)
        if rc != 0:
            return rc

    print("\n[3/3] Installing transformers, safetensors, openpyxl, pywin32, pillow, numpy, scipy...")
    rc = run_pip(["install", "-r", str(REQ_FILE)], env)
    if rc != 0:
        print("[ERROR] Failed to install requirements.txt.")
        return rc

    print("\nVerifying PyTorch & GPU status:")
    try:
        import torch  # type: ignore
        cuda_ok = torch.cuda.is_available()
        gpu = torch.cuda.get_device_name(0) if cuda_ok else "CPU"
        print(f"  PyTorch: {torch.__version__} | CUDA: {cuda_ok} | Device: {gpu}")
    except Exception as exc:
        print(f"  Verification warning: {exc}")

    print("\n============================================================")
    print("  Setup complete! Run run.bat to launch WinterFrames.")
    print("============================================================")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
