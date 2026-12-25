"""
WinterFrames Python Worker CLI (JSON-Lines IPC Bridge for the C# WPF App)
Commands:
  check-env   --model-dir <path>
  scan        --request <json_file>
  match       --request <json_file>
  generate    --request <json_file>
"""
from __future__ import annotations

import argparse
import json
import sys
import traceback
from pathlib import Path
from typing import Any, Dict

# Force UTF-8 stdout/stderr on Windows so Japanese filenames never garble!
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")


def emit(event_type: str, payload: Dict[str, Any]) -> None:
    msg = {"type": event_type, **payload}
    sys.stdout.write(json.dumps(msg, ensure_ascii=False) + "\n")
    sys.stdout.flush()


def cmd_check_env(args: argparse.Namespace) -> None:
    from matcher import detect_hardware_and_model

    info = detect_hardware_and_model(args.model_dir)
    emit("result", {"data": info})


def cmd_scan(args: argparse.Namespace) -> None:
    from scanner import scan_workspace

    req = json.loads(Path(args.request).read_text(encoding="utf-8"))
    emit("progress", {"percent": 2, "message": "Scanning old & new year folders..."})
    data = scan_workspace(
        old_root_str=req["old_root"],
        new_root_str=req["new_root"],
        include_subfolders_new=bool(req.get("include_subfolders_new", False)),
        exclude_patrol=bool(req.get("exclude_patrol", True)),
        progress_cb=lambda pct, msg: emit("progress", {"percent": pct, "message": msg}),
    )
    emit("progress", {"percent": 100, "message": f"Found {len(data['facilities'])} facilities."})
    emit("result", {"data": data})


def cmd_match(args: argparse.Namespace) -> None:
    from matcher import OfflineDINOv2Embedder, match_facility_photos

    req = json.loads(Path(args.request).read_text(encoding="utf-8"))
    model_dir = req.get("model_dir", "models/dinov2-large-reg")
    high_thr = float(req.get("high_threshold", 0.65))
    low_thr = float(req.get("low_threshold", 0.45))
    facilities = req.get("facilities", [])

    emit("progress", {"percent": 2, "message": f"Initializing model from {model_dir}..."})
    embedder = OfflineDINOv2Embedder(
        model_dir,
        progress_cb=lambda m: emit("log", {"level": "info", "message": m}),
    )
    emit("log", {
        "level": "info",
        "message": f"Engine: {embedder.engine} | Device: {embedder.device.upper()}",
    })

    results = []
    total_fac = max(1, len(facilities))
    for idx, fac in enumerate(facilities):
        fac_name = fac.get("old_folder_name", f"Facility {idx + 1}")
        old_photos = fac.get("old_photos_6_1", []) + fac.get("old_photos_6_2", [])
        new_photos = fac.get("new_photos", [])

        base_pct = int((idx / total_fac) * 95) + 5
        span_pct = max(1, int(95 / total_fac))

        emit("log", {
            "level": "info",
            "message": f"[{idx + 1}/{len(facilities)}] Matching {fac_name} ({len(old_photos)} old vs {len(new_photos)} new)",
        })

        def _item_progress(done: int, total: int, fname: str):
            pct = min(99, base_pct + int((done / max(1, total)) * span_pct))
            emit("progress", {
                "percent": pct,
                "facility": fac_name,
                "message": f"{fac_name}: {fname} ({done}/{total})",
            })

        res = match_facility_photos(
            embedder=embedder,
            old_photos=old_photos,
            new_photo_paths=new_photos,
            high_threshold=high_thr,
            low_threshold=low_thr,
            progress_cb=_item_progress,
        )
        results.append({
            "id": fac["id"],
            "old_folder_name": fac_name,
            **res,
        })

    emit("progress", {"percent": 100, "message": "AI matching complete!"})
    emit("result", {
        "data": {
            "engine": embedder.engine,
            "device": embedder.device,
            "gpu_name": embedder.info.get("gpu_name", ""),
            "facilities": results,
        }
    })


def cmd_generate(args: argparse.Namespace) -> None:
    from excel_processor import generate_facility_output

    req = json.loads(Path(args.request).read_text(encoding="utf-8"))
    output_root = req["output_root"]
    excel_engine = req.get("excel_engine", "auto")
    facilities = req.get("facilities", [])

    total = max(1, len(facilities))
    summaries = []
    for idx, fac in enumerate(facilities):
        fac_name = fac.get("old_folder_name", f"Facility {idx + 1}")
        pct = int((idx / total) * 100)
        emit("progress", {
            "percent": pct,
            "facility": fac_name,
            "message": f"[{idx + 1}/{len(facilities)}] Generating {fac_name}...",
        })
        emit("log", {"level": "info", "message": f"=== [{idx + 1}/{len(facilities)}] {fac_name} ==="})

        try:
            summary = generate_facility_output(
                facility_job=fac,
                output_root_str=output_root,
                excel_engine=excel_engine,
                log_cb=lambda m: emit("log", {"level": "info", "message": m}),
            )
            summaries.append(summary)
        except Exception as exc:
            emit("log", {"level": "error", "message": f"[ERROR] {fac_name}: {exc}"})
            summaries.append({
                "facility": fac_name,
                "output_dir": "",
                "excel_path": "",
                "copied_photos": 0,
                "excel_stats": {"engine": f"ERROR: {exc}", "sheets_updated": [], "photos_pasted": 0},
            })

    emit("progress", {"percent": 100, "message": "Batch generation complete!"})
    emit("result", {"data": {"output_root": output_root, "summaries": summaries}})


def main() -> None:
    parser = argparse.ArgumentParser(description="WinterFrames ML & Excel Worker")
    sub = parser.add_subparsers(dest="command", required=True)

    p_env = sub.add_parser("check-env")
    p_env.add_argument("--model-dir", required=True)

    p_scan = sub.add_parser("scan")
    p_scan.add_argument("--request", required=True)

    p_match = sub.add_parser("match")
    p_match.add_argument("--request", required=True)

    p_gen = sub.add_parser("generate")
    p_gen.add_argument("--request", required=True)

    args = parser.parse_args()
    try:
        if args.command == "check-env":
            cmd_check_env(args)
        elif args.command == "scan":
            cmd_scan(args)
        elif args.command == "match":
            cmd_match(args)
        elif args.command == "generate":
            cmd_generate(args)
    except Exception as exc:
        emit("error", {
            "message": str(exc),
            "traceback": traceback.format_exc(),
        })
        sys.exit(1)


if __name__ == "__main__":
    main()
