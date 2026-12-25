# Offline Model Folder: `models/dinov2-large-reg`

Place your local **DINOv2-large-reg** (`facebook/dinov2-with-registers-large`) files directly inside this folder so WinterFrames runs **100% offline**:

- `model.safetensors` (or `pytorch_model.bin`)
- `config.json`
- `preprocessor_config.json`

WinterFrames automatically detects NVIDIA GPUs (RTX 5090, RTX 3070, etc.) using CUDA FP16/BF16 and falls back safely to CPU on any machine without a GPU.
