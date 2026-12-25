"""
Pure-PyTorch implementation of DINOv2 (with or without registers) that loads
official Hugging Face checkpoints (e.g. facebook/dinov2-with-registers-large)
directly from `model.safetensors` / `pytorch_model.bin` + `config.json`.

Requires ONLY `torch` (+ `safetensors` for .safetensors files). Neither
`transformers` nor `torchvision` is imported, so ABI mismatches between torch
and torchvision (e.g. torch 2.10 + torchvision 0.22) can never crash loading.

Output matches transformers' `Dinov2WithRegistersModel(...).last_hidden_state`:
  [CLS, register_1..register_R, patch_1..patch_N]
"""
from __future__ import annotations

import json
import math
from pathlib import Path
from typing import Dict, Optional

import torch
import torch.nn as nn
import torch.nn.functional as F


_PREFIXES = ("dinov2_with_registers.", "dinov2.", "model.", "backbone.")


class _Attention(nn.Module):
    def __init__(self, dim: int, heads: int, qkv_bias: bool = True):
        super().__init__()
        self.heads = heads
        self.head_dim = dim // heads
        self.query = nn.Linear(dim, dim, bias=qkv_bias)
        self.key = nn.Linear(dim, dim, bias=qkv_bias)
        self.value = nn.Linear(dim, dim, bias=qkv_bias)
        self.dense = nn.Linear(dim, dim)

    def forward(self, x: torch.Tensor) -> torch.Tensor:
        b, n, d = x.shape
        q = self.query(x).view(b, n, self.heads, self.head_dim).transpose(1, 2)
        k = self.key(x).view(b, n, self.heads, self.head_dim).transpose(1, 2)
        v = self.value(x).view(b, n, self.heads, self.head_dim).transpose(1, 2)
        o = F.scaled_dot_product_attention(q, k, v)
        o = o.transpose(1, 2).reshape(b, n, d)
        return self.dense(o)


class _Mlp(nn.Module):
    def __init__(self, dim: int, hidden: int, act: str):
        super().__init__()
        self.fc1 = nn.Linear(dim, hidden)
        self.fc2 = nn.Linear(hidden, dim)
        self.act = act

    def forward(self, x: torch.Tensor) -> torch.Tensor:
        x = self.fc1(x)
        x = F.gelu(x, approximate="tanh") if self.act in ("gelu_new", "gelu_pytorch_tanh") else F.gelu(x)
        return self.fc2(x)


class _SwiGLU(nn.Module):
    def __init__(self, dim: int, hidden: int):
        super().__init__()
        self.weights_in = nn.Linear(dim, 2 * hidden)
        self.weights_out = nn.Linear(hidden, dim)

    def forward(self, x: torch.Tensor) -> torch.Tensor:
        x1, x2 = self.weights_in(x).chunk(2, dim=-1)
        return self.weights_out(F.silu(x1) * x2)


class _Block(nn.Module):
    def __init__(
        self,
        dim: int,
        heads: int,
        mlp_hidden: int,
        eps: float,
        act: str,
        swiglu: bool,
        qkv_bias: bool,
        ls_init: float,
    ):
        super().__init__()
        self.norm1 = nn.LayerNorm(dim, eps=eps)
        self.attn = _Attention(dim, heads, qkv_bias)
        self.ls1 = nn.Parameter(torch.full((dim,), ls_init))
        self.norm2 = nn.LayerNorm(dim, eps=eps)
        self.mlp = _SwiGLU(dim, mlp_hidden) if swiglu else _Mlp(dim, mlp_hidden, act)
        self.ls2 = nn.Parameter(torch.full((dim,), ls_init))

    def forward(self, x: torch.Tensor) -> torch.Tensor:
        x = x + self.attn(self.norm1(x)) * self.ls1
        x = x + self.mlp(self.norm2(x)) * self.ls2
        return x


class _Output:
    def __init__(self, last_hidden_state: torch.Tensor, num_prefix_tokens: int):
        self.last_hidden_state = last_hidden_state
        self.num_prefix_tokens = num_prefix_tokens


class PureDinov2WithRegisters(nn.Module):
    def __init__(self, cfg: Dict, n_positions: Optional[int] = None, mlp_hidden_override: Optional[int] = None):
        super().__init__()
        self.dim = int(cfg.get("hidden_size", 1024))
        self.depth = int(cfg.get("num_hidden_layers", 24))
        self.heads = int(cfg.get("num_attention_heads", 16))
        self.patch = int(cfg.get("patch_size", 14))
        self.image_size = int(cfg.get("image_size", 518))
        self.channels = int(cfg.get("num_channels", 3))
        self.num_registers = int(cfg.get("num_register_tokens", 0))
        eps = float(cfg.get("layer_norm_eps", 1e-6))
        act = str(cfg.get("hidden_act", "gelu"))
        swiglu = bool(cfg.get("use_swiglu_ffn", False))
        qkv_bias = bool(cfg.get("qkv_bias", True))
        ls_init = float(cfg.get("layerscale_value", 1.0))

        if mlp_hidden_override is not None:
            mlp_hidden = mlp_hidden_override
        else:
            raw_hidden = int(self.dim * float(cfg.get("mlp_ratio", 4)))
            mlp_hidden = ((int(raw_hidden * 2 / 3) + 7) // 8 * 8) if swiglu else raw_hidden

        if n_positions is None:
            n_positions = (self.image_size // self.patch) ** 2 + 1

        self.cls_token = nn.Parameter(torch.zeros(1, 1, self.dim))
        self.register_tokens = nn.Parameter(torch.zeros(1, max(self.num_registers, 1), self.dim))
        self.position_embeddings = nn.Parameter(torch.zeros(1, n_positions, self.dim))
        self.patch_proj = nn.Conv2d(self.channels, self.dim, kernel_size=self.patch, stride=self.patch)
        self.blocks = nn.ModuleList([
            _Block(self.dim, self.heads, mlp_hidden, eps, act, swiglu, qkv_bias, ls_init)
            for _ in range(self.depth)
        ])
        self.layernorm = nn.LayerNorm(self.dim, eps=eps)

    def _interp_pos(self, x: torch.Tensor, h: int, w: int) -> torch.Tensor:
        n_patch = x.shape[1] - 1
        pos = self.position_embeddings
        n_pos = pos.shape[1] - 1
        new_h, new_w = h // self.patch, w // self.patch
        if n_patch == n_pos and h == w and int(math.sqrt(n_pos)) == new_h:
            return pos
        cls_pos = pos[:, :1]
        patch_pos = pos[:, 1:]
        side = int(math.sqrt(n_pos))
        patch_pos = patch_pos.reshape(1, side, side, self.dim).permute(0, 3, 1, 2)
        target_dtype = patch_pos.dtype
        patch_pos = F.interpolate(
            patch_pos.float(),
            size=(new_h, new_w),
            mode="bicubic",
            align_corners=False,
            antialias=True,
        ).to(target_dtype)
        patch_pos = patch_pos.permute(0, 2, 3, 1).reshape(1, -1, self.dim)
        return torch.cat([cls_pos, patch_pos], dim=1)

    def forward(self, pixel_values: torch.Tensor, **_ignored) -> _Output:
        b, _, h, w = pixel_values.shape
        x = self.patch_proj(pixel_values.to(self.patch_proj.weight.dtype))
        x = x.flatten(2).transpose(1, 2)
        x = torch.cat([self.cls_token.expand(b, -1, -1), x], dim=1)
        x = x + self._interp_pos(x, h, w)
        if self.num_registers > 0:
            x = torch.cat([x[:, :1], self.register_tokens.expand(b, -1, -1), x[:, 1:]], dim=1)
        for blk in self.blocks:
            x = blk(x)
        x = self.layernorm(x)
        return _Output(x, 1 + self.num_registers)


def _strip_prefix(k: str) -> str:
    for p in _PREFIXES:
        if k.startswith(p):
            return k[len(p):]
    return k


def _map_key(k: str) -> Optional[str]:
    k = _strip_prefix(k)
    simple = {
        "embeddings.cls_token": "cls_token",
        "embeddings.register_tokens": "register_tokens",
        "embeddings.position_embeddings": "position_embeddings",
        "embeddings.patch_embeddings.projection.weight": "patch_proj.weight",
        "embeddings.patch_embeddings.projection.bias": "patch_proj.bias",
        "layernorm.weight": "layernorm.weight",
        "layernorm.bias": "layernorm.bias",
    }
    if k in simple:
        return simple[k]
    if k.startswith("encoder.layer."):
        rest = k[len("encoder.layer."):]
        idx, _, sub = rest.partition(".")
        sub_map = {
            "norm1.weight": "norm1.weight",
            "norm1.bias": "norm1.bias",
            "norm2.weight": "norm2.weight",
            "norm2.bias": "norm2.bias",
            # transformers v4 attention names
            "attention.attention.query.weight": "attn.query.weight",
            "attention.attention.query.bias": "attn.query.bias",
            "attention.attention.key.weight": "attn.key.weight",
            "attention.attention.key.bias": "attn.key.bias",
            "attention.attention.value.weight": "attn.value.weight",
            "attention.attention.value.bias": "attn.value.bias",
            "attention.output.dense.weight": "attn.dense.weight",
            "attention.output.dense.bias": "attn.dense.bias",
            # transformers v5 attention names
            "attention.q_proj.weight": "attn.query.weight",
            "attention.q_proj.bias": "attn.query.bias",
            "attention.k_proj.weight": "attn.key.weight",
            "attention.k_proj.bias": "attn.key.bias",
            "attention.v_proj.weight": "attn.value.weight",
            "attention.v_proj.bias": "attn.value.bias",
            "attention.o_proj.weight": "attn.dense.weight",
            "attention.o_proj.bias": "attn.dense.bias",
            # LayerScale
            "layer_scale1.lambda1": "ls1",
            "layer_scale2.lambda1": "ls2",
            # Standard MLP
            "mlp.fc1.weight": "mlp.fc1.weight",
            "mlp.fc1.bias": "mlp.fc1.bias",
            "mlp.fc2.weight": "mlp.fc2.weight",
            "mlp.fc2.bias": "mlp.fc2.bias",
            # SwiGLU (v4 fused)
            "mlp.weights_in.weight": "mlp.weights_in.weight",
            "mlp.weights_in.bias": "mlp.weights_in.bias",
            "mlp.weights_out.weight": "mlp.weights_out.weight",
            "mlp.weights_out.bias": "mlp.weights_out.bias",
            # SwiGLU (v5 down_proj)
            "mlp.down_proj.weight": "mlp.weights_out.weight",
            "mlp.down_proj.bias": "mlp.weights_out.bias",
        }
        if sub in sub_map:
            return f"blocks.{idx}.{sub_map[sub]}"
    return None  # e.g. embeddings.mask_token (unused at inference)


def _read_state_dict(model_dir: Path) -> Dict[str, torch.Tensor]:
    st_file = model_dir / "model.safetensors"
    idx_file = model_dir / "model.safetensors.index.json"
    bin_file = model_dir / "pytorch_model.bin"
    if st_file.is_file() or idx_file.is_file():
        from safetensors.torch import load_file
        if st_file.is_file():
            return load_file(str(st_file), device="cpu")
        index = json.loads(idx_file.read_text(encoding="utf-8"))
        sd: Dict[str, torch.Tensor] = {}
        for shard in sorted(set(index.get("weight_map", {}).values())):
            sd.update(load_file(str(model_dir / shard), device="cpu"))
        return sd
    if bin_file.is_file():
        try:
            return torch.load(str(bin_file), map_location="cpu", weights_only=True)
        except TypeError:
            return torch.load(str(bin_file), map_location="cpu")
    raise FileNotFoundError(f"No model.safetensors / pytorch_model.bin found in {model_dir}")


def load_pure_dinov2(model_dir: str) -> PureDinov2WithRegisters:
    """Build the network from config.json + checkpoint tensor shapes and load weights strictly."""
    mdir = Path(model_dir)
    cfg_path = mdir / "config.json"
    cfg = json.loads(cfg_path.read_text(encoding="utf-8")) if cfg_path.is_file() else {}
    raw = _read_state_dict(mdir)

    # Normalize stripped keys for shape inspection
    stripped = {_strip_prefix(k): v for k, v in raw.items()}

    if "embeddings.register_tokens" in stripped:
        cfg["num_register_tokens"] = int(stripped["embeddings.register_tokens"].shape[1])
    elif "num_register_tokens" not in cfg:
        cfg["num_register_tokens"] = 0

    if "embeddings.patch_embeddings.projection.weight" in stripped:
        pw = stripped["embeddings.patch_embeddings.projection.weight"]
        cfg["hidden_size"] = int(pw.shape[0])
        cfg["num_channels"] = int(pw.shape[1])
        cfg["patch_size"] = int(pw.shape[2])

    n_positions: Optional[int] = None
    if "embeddings.position_embeddings" in stripped:
        n_positions = int(stripped["embeddings.position_embeddings"].shape[1])

    # Detect depth from encoder.layer.<idx>.*
    layer_indices = []
    for sk in stripped:
        if sk.startswith("encoder.layer."):
            idx_str = sk[len("encoder.layer."):].partition(".")[0]
            if idx_str.isdigit():
                layer_indices.append(int(idx_str))
    if layer_indices:
        cfg["num_hidden_layers"] = max(layer_indices) + 1

    # Detect SwiGLU vs MLP and exact hidden dim from layer 0
    is_swiglu = any(".mlp.weights_in." in k or ".mlp.gate_proj." in k for k in stripped)
    cfg["use_swiglu_ffn"] = is_swiglu
    mlp_hidden_override: Optional[int] = None
    if "encoder.layer.0.mlp.fc1.weight" in stripped:
        mlp_hidden_override = int(stripped["encoder.layer.0.mlp.fc1.weight"].shape[0])
    elif "encoder.layer.0.mlp.weights_out.weight" in stripped:
        mlp_hidden_override = int(stripped["encoder.layer.0.mlp.weights_out.weight"].shape[1])
    elif "encoder.layer.0.mlp.down_proj.weight" in stripped:
        mlp_hidden_override = int(stripped["encoder.layer.0.mlp.down_proj.weight"].shape[1])

    # Detect qkv_bias from layer 0
    has_q_bias = (
        "encoder.layer.0.attention.attention.query.bias" in stripped
        or "encoder.layer.0.attention.q_proj.bias" in stripped
    )
    cfg["qkv_bias"] = has_q_bias

    model = PureDinov2WithRegisters(cfg, n_positions=n_positions, mlp_hidden_override=mlp_hidden_override)
    mapped: Dict[str, torch.Tensor] = {}
    for k, v in raw.items():
        nk = _map_key(k)
        if nk is not None:
            mapped[nk] = v

    # Handle transformers v5 split SwiGLU (gate_proj + up_proj -> fused weights_in)
    if is_swiglu:
        for i in range(model.depth):
            gw = stripped.get(f"encoder.layer.{i}.mlp.gate_proj.weight")
            uw = stripped.get(f"encoder.layer.{i}.mlp.up_proj.weight")
            if gw is not None and uw is not None:
                mapped[f"blocks.{i}.mlp.weights_in.weight"] = torch.cat([gw, uw], dim=0)
            gb = stripped.get(f"encoder.layer.{i}.mlp.gate_proj.bias")
            ub = stripped.get(f"encoder.layer.{i}.mlp.up_proj.bias")
            if gb is not None and ub is not None:
                mapped[f"blocks.{i}.mlp.weights_in.bias"] = torch.cat([gb, ub], dim=0)

    if model.num_registers == 0:
        mapped.setdefault("register_tokens", model.register_tokens.detach().clone())

    missing, unexpected = model.load_state_dict(mapped, strict=False)
    if missing or unexpected:
        raise RuntimeError(
            f"DINOv2 weight mismatch: missing={list(missing)[:6]} unexpected={list(unexpected)[:6]}"
        )
    model.eval()
    return model
