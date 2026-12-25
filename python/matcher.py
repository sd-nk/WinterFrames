"""
WinterFrames - Offline DINOv2-large-reg Photo Matching Engine
Supports NVIDIA RTX 5090 / RTX 3070 (CUDA FP16/BF16), CPU fallback, and
automatic lightweight visual-embedding fallback when model weights are absent.
"""
from __future__ import annotations

import os
import time
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

import numpy as np
from PIL import Image, ImageOps
from scipy.optimize import linear_sum_assignment


def _torchvision_is_healthy() -> bool:
    """
    Check torchvision in a SEPARATE process so a broken/mismatched torchvision
    (e.g. torch 2.10 + torchvision 0.22 -> 'operator torchvision::nms does not exist')
    can never half-register ops inside this process.
    """
    import subprocess
    import sys
    try:
        r = subprocess.run(
            [sys.executable, "-c", "import torchvision; torchvision.transforms.InterpolationMode"],
            capture_output=True, timeout=120,
        )
        return r.returncode == 0
    except Exception:
        return False


def _block_torchvision_for_transformers() -> None:
    """Make transformers believe torchvision is not installed (before importing it)."""
    import importlib.abc
    import importlib.metadata
    import importlib.util
    import sys

    os.environ["USE_TORCHVISION"] = "0"
    for k in [k for k in list(sys.modules) if k == "torchvision" or k.startswith("torchvision.")]:
        sys.modules.pop(k, None)

    class _TVBlocker(importlib.abc.MetaPathFinder):
        def find_spec(self, fullname, path=None, target=None):
            if fullname == "torchvision" or fullname.startswith("torchvision."):
                raise ModuleNotFoundError(f"No module named '{fullname}' (disabled by WinterFrames)")
            return None

    if not any(type(f).__name__ == "_TVBlocker" for f in sys.meta_path):
        sys.meta_path.insert(0, _TVBlocker())

    _orig_find_spec = importlib.util.find_spec
    def _find_spec(name, package=None):
        if name == "torchvision" or str(name).startswith("torchvision."):
            return None
        return _orig_find_spec(name, package)
    importlib.util.find_spec = _find_spec

    _orig_version = importlib.metadata.version
    def _version(name):
        if str(name).lower() == "torchvision":
            raise importlib.metadata.PackageNotFoundError(name)
        return _orig_version(name)
    importlib.metadata.version = _version

    iu = sys.modules.get("transformers.utils.import_utils")
    if iu is not None:
        try:
            iu._torchvision_available = False
            iu.is_torchvision_available = lambda: False
        except Exception:
            pass


def detect_hardware_and_model(model_dir: str) -> Dict[str, Any]:
    """
    Inspect available compute hardware (CUDA GPU vs CPU) and verify whether
    offline DINOv2-large-reg weights exist in model_dir.
    """
    model_path = Path(model_dir)
    has_weights = False
    weight_files: List[str] = []
    if model_path.is_dir():
        for fname in ("model.safetensors", "pytorch_model.bin", "model.safetensors.index.json"):
            if (model_path / fname).is_file():
                has_weights = True
                weight_files.append(fname)

    torch_available = False
    transformers_available = False
    cuda_available = False
    torch_cuda_version = ""
    gpu_name = ""
    device_note = ""

    # Check if an NVIDIA GPU physically exists on this machine via nvidia-smi
    nvidia_gpu_detected = ""
    try:
        import subprocess
        smi = subprocess.run(
            ["nvidia-smi", "--query-gpu=name", "--format=csv,noheader"],
            capture_output=True,
            text=True,
            timeout=3,
        )
        if smi.returncode == 0 and smi.stdout.strip():
            nvidia_gpu_detected = smi.stdout.strip().splitlines()[0].strip()
    except Exception:
        pass

    try:
        import torch  # type: ignore
        torch_available = True
        torch_cuda_version = str(torch.version.cuda or "")
        if torch.cuda.is_available():
            try:
                gpu_name = torch.cuda.get_device_name(0)
                # Quick smoke test for newer GPUs (e.g. RTX 5090 sm_120)
                test_t = torch.zeros((2, 2), device="cuda")
                _ = (test_t + 1.0).sum().item()
                cuda_available = True
            except Exception as exc:
                cuda_available = False
                device_note = (
                    f"GPU detected ({gpu_name}), but PyTorch CUDA ({torch_cuda_version}) failed: {exc}. "
                    "Run setup_python.bat to install CUDA 12.8 PyTorch (supports RTX 5090 & RTX 3070)."
                )
        elif nvidia_gpu_detected:
            gpu_name = nvidia_gpu_detected
            device_note = (
                f"NVIDIA GPU detected ({nvidia_gpu_detected}), but CPU-only PyTorch is installed. "
                "Run setup_python.bat to enable GPU acceleration."
            )
    except Exception:
        if nvidia_gpu_detected:
            gpu_name = nvidia_gpu_detected

    try:
        import importlib.util
        transformers_available = importlib.util.find_spec("transformers") is not None
    except Exception:
        pass
    safetensors_available = False
    try:
        import importlib.util
        safetensors_available = importlib.util.find_spec("safetensors") is not None
    except Exception:
        pass

    # Built-in pure-PyTorch DINOv2 loader needs only torch (+ safetensors for .safetensors)
    loader_ok = transformers_available or safetensors_available or ("pytorch_model.bin" in weight_files)
    ready_dinov2 = has_weights and torch_available and loader_ok
    device = "cuda" if (ready_dinov2 and cuda_available) else "cpu"

    return {
        "model_dir": str(model_path),
        "has_weights": has_weights,
        "weight_files": weight_files,
        "torch_available": torch_available,
        "torch_cuda_version": torch_cuda_version,
        "transformers_available": transformers_available,
        "cuda_available": cuda_available,
        "gpu_name": gpu_name,
        "device": device,
        "ready_dinov2": ready_dinov2,
        "engine": "dinov2-large-reg" if ready_dinov2 else "fallback-visual",
        "note": device_note,
    }


def _load_rgb_image(path: str) -> Image.Image:
    with Image.open(path) as img:
        img = ImageOps.exif_transpose(img)
        return img.convert("RGB")


def _fallback_embed_image(path: str) -> np.ndarray:
    """
    Fast offline visual descriptor (HSV spatial color pyramid + Sobel gradient
    orientation grid) used ONLY if models/dinov2-large-reg weights are not yet placed.
    """
    img = _load_rgb_image(path).resize((256, 256), Image.Resampling.BILINEAR)
    arr = np.asarray(img, dtype=np.float32) / 255.0

    # 4x4 spatial color mean/std (4*4*6 = 96 dims)
    feats: List[np.ndarray] = []
    for gy in range(4):
        for gx in range(4):
            patch = arr[gy * 64 : (gy + 1) * 64, gx * 64 : (gx + 1) * 64]
            feats.append(patch.mean(axis=(0, 1)))
            feats.append(patch.std(axis=(0, 1)))

    # Global HSV histogram (16+8+8 = 32 dims)
    hsv = np.asarray(img.convert("HSV"), dtype=np.float32) / 255.0
    h_hist, _ = np.histogram(hsv[:, :, 0], bins=16, range=(0.0, 1.0), density=True)
    s_hist, _ = np.histogram(hsv[:, :, 1], bins=8, range=(0.0, 1.0), density=True)
    v_hist, _ = np.histogram(hsv[:, :, 2], bins=8, range=(0.0, 1.0), density=True)
    feats.extend([h_hist * 0.25, s_hist * 0.25, v_hist * 0.25])

    # 8x8 grayscale luminance + edge magnitude grid (128 dims)
    gray = 0.299 * arr[:, :, 0] + 0.587 * arr[:, :, 1] + 0.114 * arr[:, :, 2]
    gx_arr = np.abs(np.diff(gray, axis=1, prepend=gray[:, :1]))
    gy_arr = np.abs(np.diff(gray, axis=0, prepend=gray[:1, :]))
    edge = np.sqrt(gx_arr * gx_arr + gy_arr * gy_arr)
    for r in range(8):
        for c in range(8):
            g_blk = gray[r * 32 : (r + 1) * 32, c * 32 : (c + 1) * 32]
            e_blk = edge[r * 32 : (r + 1) * 32, c * 32 : (c + 1) * 32]
            feats.append(np.array([g_blk.mean(), e_blk.mean()], dtype=np.float32))

    vec = np.concatenate(feats).astype(np.float32)
    norm = np.linalg.norm(vec)
    if norm > 1e-8:
        vec /= norm
    return vec


class OfflineDINOv2Embedder:
    """
    Loads local offline DINOv2-large-reg (facebook/dinov2-with-registers-large)
    from models/dinov2-large-reg with zero network calls.
    """

    def __init__(self, model_dir: str, progress_cb: Optional[Callable[[str], None]] = None):
        self.model_dir = model_dir
        self.info = detect_hardware_and_model(model_dir)
        self.engine = self.info["engine"]
        self.device = self.info["device"]
        self.model = None
        self.processor = None
        self._torch = None

        if self.info["ready_dinov2"]:
            if progress_cb:
                progress_cb(
                    f"Loading offline DINOv2-large-reg on {self.device.upper()}"
                    + (f" ({self.info['gpu_name']})" if self.device == "cuda" else "")
                )
            import json
            import torch  # type: ignore

            os.environ["HF_HUB_OFFLINE"] = "1"
            os.environ["TRANSFORMERS_OFFLINE"] = "1"
            self._torch = torch

            # Read preprocessor_config.json directly (zero torchvision dependency)
            self._img_size = 224
            self._mean = np.array([0.485, 0.456, 0.406], dtype=np.float32).reshape(1, 3, 1, 1)
            self._std = np.array([0.229, 0.224, 0.225], dtype=np.float32).reshape(1, 3, 1, 1)
            pp_cfg_path = Path(model_dir) / "preprocessor_config.json"
            if pp_cfg_path.is_file():
                try:
                    pp_cfg = json.loads(pp_cfg_path.read_text(encoding="utf-8"))
                    crop = pp_cfg.get("crop_size") or pp_cfg.get("size") or {}
                    if isinstance(crop, dict):
                        self._img_size = int(crop.get("height") or crop.get("shortest_edge") or 224)
                    elif isinstance(crop, int):
                        self._img_size = crop
                    if "image_mean" in pp_cfg:
                        self._mean = np.array(pp_cfg["image_mean"], dtype=np.float32).reshape(1, 3, 1, 1)
                    if "image_std" in pp_cfg:
                        self._std = np.array(pp_cfg["image_std"], dtype=np.float32).reshape(1, 3, 1, 1)
                except Exception:
                    pass
            self.processor = None  # always use the built-in PIL+NumPy preprocessor

            # 1) Built-in pure-PyTorch DINOv2 (no transformers / torchvision at all)
            pure_err = None
            try:
                import sys as _sys
                _here = str(Path(__file__).resolve().parent)
                if _here not in _sys.path:
                    _sys.path.insert(0, _here)
                from dinov2_pure import load_pure_dinov2
                self.model = load_pure_dinov2(model_dir)
                if progress_cb:
                    progress_cb("DINOv2 loaded with built-in pure PyTorch engine (no torchvision needed).")
            except Exception as exc:
                pure_err = exc
                self.model = None

            # 2) Fallback: transformers, with torchvision disabled if it is broken
            if self.model is None:
                if progress_cb:
                    progress_cb(f"Built-in loader failed ({pure_err}); trying transformers...")
                if not _torchvision_is_healthy():
                    _block_torchvision_for_transformers()
                    if progress_cb:
                        progress_cb("Mismatched torchvision detected and disabled for transformers.")
                from transformers import AutoModel  # type: ignore
                self.model = AutoModel.from_pretrained(model_dir, local_files_only=True)
                self.model.eval()

            try:
                self.model.to(self.device)
            except Exception as exc:
                # Fallback to CPU if GPU transfer fails (e.g. VRAM or unsupported sm)
                self.device = "cpu"
                self.info["device"] = "cpu"
                self.info["note"] = f"Moved to CPU due to GPU error: {exc}"
                self.model.to("cpu")

    def _preprocess_batch(self, images: List[Image.Image]):
        torch = self._torch
        if self.processor is not None:
            inputs = self.processor(images=images, return_tensors="pt")
            return {k: v.to(self.device, non_blocking=True) for k, v in inputs.items()}

        # Built-in exact DINOv2 preprocessing (zero torchvision dependency!)
        sz = getattr(self, "_img_size", 224)
        mean = getattr(self, "_mean", np.array([0.485, 0.456, 0.406], dtype=np.float32).reshape(1, 3, 1, 1))
        std = getattr(self, "_std", np.array([0.229, 0.224, 0.225], dtype=np.float32).reshape(1, 3, 1, 1))
        batch_np = []
        for im in images:
            im_r = ImageOps.fit(im, (sz, sz), method=Image.Resampling.BICUBIC)
            a = np.asarray(im_r, dtype=np.float32) / 255.0
            a = np.transpose(a, (2, 0, 1))
            batch_np.append(a)
        arr = (np.stack(batch_np, axis=0) - mean) / std
        return {"pixel_values": torch.from_numpy(arr).to(self.device, non_blocking=True)}

    def embed_paths(
        self,
        image_paths: List[str],
        batch_size: Optional[int] = None,
        on_item: Optional[Callable[[int, int, str], None]] = None,
    ) -> np.ndarray:
        """Compute L2-normalized embeddings for a list of image paths."""
        total = len(image_paths)
        if total == 0:
            return np.zeros((0, 1), dtype=np.float32)

        if self.model is None:
            vecs = []
            for idx, p in enumerate(image_paths):
                vecs.append(_fallback_embed_image(p))
                if on_item:
                    on_item(idx + 1, total, p)
            return np.stack(vecs, axis=0)

        torch = self._torch
        if batch_size is None:
            batch_size = 16 if self.device == "cuda" else 4

        use_amp = self.device == "cuda"
        amp_dtype = (
            torch.bfloat16
            if (use_amp and torch.cuda.is_bf16_supported())
            else torch.float16
        )

        all_vecs: List[np.ndarray] = []
        done = 0
        with torch.inference_mode():
            for start in range(0, total, batch_size):
                chunk_paths = image_paths[start : start + batch_size]
                pil_images = [_load_rgb_image(p) for p in chunk_paths]
                inputs = self._preprocess_batch(pil_images)

                if use_amp:
                    with torch.amp.autocast("cuda", dtype=amp_dtype):
                        outputs = self.model(**inputs)
                else:
                    outputs = self.model(**inputs)

                # Use CLS token + mean of patch tokens (excluding register tokens)
                last_hidden = outputs.last_hidden_state.float()
                cls_tok = last_hidden[:, 0, :]
                patch_start = int(
                    getattr(
                        outputs,
                        "num_prefix_tokens",
                        1 + int(getattr(getattr(self.model, "config", None), "num_register_tokens", 0)),
                    )
                )
                patch_mean = last_hidden[:, patch_start:, :].mean(dim=1)
                emb = torch.cat([cls_tok, patch_mean], dim=-1)
                emb = torch.nn.functional.normalize(emb, p=2, dim=-1)
                all_vecs.append(emb.cpu().numpy().astype(np.float32))

                done += len(chunk_paths)
                if on_item:
                    on_item(done, total, chunk_paths[-1])

        return np.concatenate(all_vecs, axis=0)


def match_facility_photos(
    embedder: OfflineDINOv2Embedder,
    old_photos: List[Dict[str, Any]],
    new_photo_paths: List[str],
    high_threshold: float = 0.65,
    low_threshold: float = 0.45,
    top_k: int = 5,
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
) -> Dict[str, Any]:
    """
    Match all old photos (from both 様式6-1 and 様式6-2 combined) against all
    new year photos using optimal global 1-to-1 Hungarian assignment on DINOv2
    cosine similarity, plus Top-K alternative suggestions for interactive review.
    """
    t0 = time.perf_counter()
    old_paths = [p["path"] for p in old_photos]
    total_imgs = len(old_paths) + len(new_photo_paths)

    def _old_cb(done: int, _t: int, cur_p: str):
        if progress_cb:
            progress_cb(done, total_imgs, Path(cur_p).name)

    def _new_cb(done: int, _t: int, cur_p: str):
        if progress_cb:
            progress_cb(len(old_paths) + done, total_imgs, Path(cur_p).name)

    old_embs = embedder.embed_paths(old_paths, on_item=_old_cb)
    new_embs = embedder.embed_paths(new_photo_paths, on_item=_new_cb)

    matches: List[Dict[str, Any]] = []
    assigned_new_indices = set()

    if len(old_paths) > 0 and len(new_photo_paths) > 0:
        # Cosine similarity matrix: shape (N_old, N_new), values in [-1, 1]
        sim_matrix = np.matmul(old_embs, new_embs.T)
        sim_matrix = np.clip(sim_matrix, -1.0, 1.0)

        # Hungarian optimal 1-to-1 assignment maximizing total cosine similarity
        row_ind, col_ind = linear_sum_assignment(-sim_matrix)
        assignment: Dict[int, int] = {int(r): int(c) for r, c in zip(row_ind, col_ind)}

        for o_idx, old_item in enumerate(old_photos):
            scores_row = sim_matrix[o_idx]
            ranked_indices = np.argsort(-scores_row)

            candidates = []
            for n_idx in ranked_indices[: max(top_k, 10)]:
                n_i = int(n_idx)
                candidates.append({
                    "new_path": new_photo_paths[n_i],
                    "new_filename": Path(new_photo_paths[n_i]).name,
                    "score": round(float(scores_row[n_i]), 4),
                })

            matched_n_idx = assignment.get(o_idx)
            if matched_n_idx is not None:
                best_score = float(scores_row[matched_n_idx])
                assigned_new_indices.add(matched_n_idx)
                matched_path = new_photo_paths[matched_n_idx]
                matched_name = Path(matched_path).name
                if best_score >= high_threshold:
                    status = "high"
                elif best_score >= low_threshold:
                    status = "review"
                else:
                    status = "low"
            else:
                best_score = 0.0
                matched_path = ""
                matched_name = ""
                status = "unmatched"

            matches.append({
                "old_path": old_item["path"],
                "old_filename": old_item["filename"],
                "category": old_item["category"],
                "photo_number": old_item["photo_number"],
                "photo_label": old_item["photo_label"],
                "caption": old_item["caption"],
                "matched_new_path": matched_path,
                "matched_new_filename": matched_name,
                "score": round(best_score, 4),
                "status": status,
                "action": "replace" if matched_path else "skip",
                "candidates": candidates,
            })
    else:
        for old_item in old_photos:
            matches.append({
                "old_path": old_item["path"],
                "old_filename": old_item["filename"],
                "category": old_item["category"],
                "photo_number": old_item["photo_number"],
                "photo_label": old_item["photo_label"],
                "caption": old_item["caption"],
                "matched_new_path": "",
                "matched_new_filename": "",
                "score": 0.0,
                "status": "unmatched",
                "action": "skip",
                "candidates": [],
            })

    unassigned_new = [
        {"path": new_photo_paths[i], "filename": Path(new_photo_paths[i]).name}
        for i in range(len(new_photo_paths))
        if i not in assigned_new_indices
    ]

    elapsed = round(time.perf_counter() - t0, 2)
    return {
        "engine": embedder.engine,
        "device": embedder.device,
        "elapsed_seconds": elapsed,
        "matches": matches,
        "unassigned_new_photos": unassigned_new,
    }
