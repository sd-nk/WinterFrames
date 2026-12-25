"""
End-to-end automated test for WinterFrames Python pipeline:
Creates a realistic mock dam folder structure (matching 039-00_二又砂防堰堤 + R07 +
様式6-1 / 様式6-2 photos + .xlsx/.xlsm workbook with 様式-6-1, 様式-6-2, 様式-7-1, 様式-7-2),
runs worker.py scan -> match -> generate, and asserts every requirement!
"""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from PIL import Image, ImageDraw

REPO_ROOT = Path(__file__).resolve().parent.parent
WORKER = REPO_ROOT / "python" / "worker.py"


def _make_photo(path: Path, bg_rgb: tuple[int, int, int], accent_rgb: tuple[int, int, int], pattern: int) -> None:
    img = Image.new("RGB", (320, 240), bg_rgb)
    draw = ImageDraw.Draw(img)
    if pattern == 0:
        draw.rectangle([20, 120, 300, 220], fill=accent_rgb)
    elif pattern == 1:
        draw.ellipse([80, 40, 240, 200], fill=accent_rgb)
    elif pattern == 2:
        draw.polygon([(20, 220), (160, 30), (300, 220)], fill=accent_rgb)
    elif pattern == 3:
        draw.rectangle([10, 10, 150, 230], fill=accent_rgb)
    else:
        draw.rectangle([170, 10, 310, 230], fill=accent_rgb)
    img.save(path, format="JPEG", quality=92)


def _run_worker(cmd: str, req_obj: dict) -> dict:
    with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False, encoding="utf-8") as tf:
        json.dump(req_obj, tf, ensure_ascii=False)
        req_path = tf.name
    try:
        proc = subprocess.run(
            [sys.executable, str(WORKER), cmd, "--request", req_path],
            capture_output=True,
            text=True,
            encoding="utf-8",
            check=True,
        )
        result = None
        for line in proc.stdout.splitlines():
            line = line.strip()
            if not line.startswith("{"):
                continue
            ev = json.loads(line)
            if ev.get("type") == "result":
                result = ev["data"]
        assert result is not None, f"No result emitted for {cmd}. stdout={proc.stdout}"
        return result
    finally:
        Path(req_path).unlink(missing_ok=True)


def test_full_pipeline() -> None:
    with tempfile.TemporaryDirectory(prefix="wf_test_") as tmp:
        root = Path(tmp)
        old_root = root / "old_year"
        new_root = root / "new_year"
        out_root = root / "Generated_Output"

        # 1) Build realistic Old Year facility structure
        fac_old = old_root / "039-00_二又砂防堰堤" / "R07"
        p_root = fac_old / "039-00_二又砂防堰堤（点検写真）"
        d61 = p_root / "様式6-1_施設及び変状状況"
        d62 = p_root / "様式6-2_施設周辺状況"
        d61.mkdir(parents=True)
        d62.mkdir(parents=True)

        # Create old photos with distinct visual patterns
        old_p0 = d61 / "0_全景.JPG"
        old_p3 = d61 / "3_副堰堤右岸袖部.JPG"
        old_p14 = d61 / "14_銘板状況.JPG"
        old_s1 = d62 / "1_本堰堤左岸下流面崩壊.JPG"
        _make_photo(old_p0, (30, 120, 50), (200, 220, 255), 0)
        _make_photo(old_p3, (120, 90, 60), (240, 200, 40), 1)
        _make_photo(old_p14, (40, 40, 140), (255, 100, 100), 2)
        _make_photo(old_s1, (160, 60, 40), (50, 220, 180), 3)

        # Build mock Excel workbook with 様式-6-1, 様式-6-2, 様式-7-1, 様式-7-2
        wb = openpyxl.Workbook()
        ws61 = wb.active
        ws61.title = "様式-6-1_写真帳（施設及び変状状況）"
        ws61["U3"] = "地整"
        ws61["V3"] = "関東地方整備局"
        ws61["U4"] = "事務所"
        ws61["V4"] = "利根川水系砂防事務所"
        ws61["U5"] = "点検種別"
        ws61["V5"] = "定期点検"
        ws61["U6"] = "点検手法"
        ws61["V6"] = "人力点検"
        ws61["U7"] = "点検年月日"
        ws61["V7"] = "2025(令和7)年6月17日"
        ws61["U8"] = "点検時刻"
        ws61["V8"] = "16時10分"
        ws61["W8"] = "～"
        ws61["X8"] = "17時40分"
        ws61["U9"] = "点検者"
        ws61["V9"] = "松本、鈴木、太田"

        ws61["B11"] = "写真番号"
        ws61["C11"] = "全景"
        ws61["O11"] = "写真番号"
        ws61["P11"] = 3
        ws61["B31"] = "写真番号"
        ws61["C31"] = 14

        ws62 = wb.create_sheet("様式-6-2_写真帳 (施設周辺状況)")
        ws62["B11"] = "写真番号"
        ws62["C11"] = 1

        ws71 = wb.create_sheet("様式-7-1_進行性確認（施設及び変状状況）")
        ws71["A3"] = "写真\n番号"
        ws71["C3"] = "今回調査"
        ws71["D3"] = "日時"
        ws71["E3"] = "17日06月25年"
        ws71["J3"] = "前回調査"
        ws71["K3"] = "日時"
        ws71["L3"] = "00日01月00年"
        ws71["A6"] = 14
        ws71.add_image(XLImage(str(old_p14)), "C6")

        ws72 = wb.create_sheet("様式-7-2_進行性確認 （施設周辺状況)")
        ws72["A3"] = "写真\n番号"
        ws72["C3"] = "今回調査"
        ws72["D3"] = "日時"
        ws72["E3"] = "17日06月25年"
        ws72["J3"] = "前回調査"
        ws72["K3"] = "日時"
        ws72["L3"] = "00日01月00年"
        ws72["A6"] = 1
        ws72.add_image(XLImage(str(old_s1)), "C6")

        excel_path = fac_old / "03_【83_利根川水系砂防事務所_039_二又砂防堰堤】R7_砂防点検台帳.xlsx"
        wb.save(excel_path)
        wb.close()

        # 2) Build New Year folder with slightly different name (no underscore!) & raw IMG_ names
        fac_new = new_root / "039-00二又砂防堰堤"
        fac_new.mkdir(parents=True)
        # Shuffled filenames with matching visual content (slight color jitter like real next-year lighting)
        _make_photo(fac_new / "IMG_3006.JPG", (162, 62, 42), (48, 218, 178), 3)  # matches 6-2 #1
        _make_photo(fac_new / "IMG_3007.JPG", (32, 122, 52), (198, 218, 252), 0)  # matches 6-1 #0
        _make_photo(fac_new / "IMG_3008.JPG", (42, 42, 142), (252, 102, 102), 2)  # matches 6-1 #14
        _make_photo(fac_new / "IMG_3010.JPG", (122, 92, 62), (238, 198, 42), 1)   # matches 6-1 #3

        # 3) Run SCAN
        scan_res = _run_worker("scan", {"old_root": str(old_root), "new_root": str(new_root)})
        assert len(scan_res["facilities"]) == 1
        fac = scan_res["facilities"][0]
        assert fac["new_folder_name"] == "039-00二又砂防堰堤"
        assert fac["excel_metadata"]["bureau"] == "関東地方整備局"
        assert fac["excel_metadata"]["office"] == "利根川水系砂防事務所"
        assert fac["old_photo_count"] == 4
        assert fac["new_photo_count"] == 4

        # 4) Run MATCH
        match_res = _run_worker("match", {
            "model_dir": str(REPO_ROOT / "models" / "dinov2-large-reg"),
            "facilities": [fac],
        })
        matches = match_res["facilities"][0]["matches"]
        match_by_old = {m["old_filename"]: m["matched_new_filename"] for m in matches}
        assert match_by_old["0_全景.JPG"] == "IMG_3007.JPG", f"Unexpected: {match_by_old}"
        assert match_by_old["3_副堰堤右岸袖部.JPG"] == "IMG_3010.JPG", f"Unexpected: {match_by_old}"
        assert match_by_old["14_銘板状況.JPG"] == "IMG_3008.JPG", f"Unexpected: {match_by_old}"
        assert match_by_old["1_本堰堤左岸下流面崩壊.JPG"] == "IMG_3006.JPG", f"Unexpected: {match_by_old}"

        # 5) Run GENERATE
        gen_res = _run_worker("generate", {
            "output_root": str(out_root),
            "excel_engine": "openpyxl",
            "facilities": [{
                "old_folder_name": fac["old_folder_name"],
                "old_folder_path": fac["old_folder_path"],
                "excel_path": fac["excel_path"],
                "form6_1_dir": fac["form6_1_dir"],
                "form6_2_dir": fac["form6_2_dir"],
                "metadata": {
                    "bureau": "関東地方整備局",
                    "office": "利根川水系砂防事務所",
                    "inspection_type": "定期点検",
                    "inspection_method": "人力点検",
                    "inspection_date": "2026-08-27",
                    "start_time": "10:15",
                    "end_time": "11:45",
                    "inspectors": "山田、佐藤",
                },
                "matches": matches,
            }],
        })
        summary = gen_res["summaries"][0]
        assert summary["copied_photos"] == 4
        out_excel = Path(summary["excel_path"])
        assert out_excel.is_file()

        # Verify updated Excel workbook!
        wb_out = openpyxl.load_workbook(out_excel)
        o61 = wb_out["様式-6-1_写真帳（施設及び変状状況）"]
        assert o61["V7"].value == "2026(令和8)年8月27日"
        assert o61["V8"].value == "10時15分"
        assert o61["X8"].value == "11時45分"
        assert o61["V9"].value == "山田、佐藤"
        assert len(o61._images) == 3

        o62 = wb_out["様式-6-2_写真帳 (施設周辺状況)"]
        assert len(o62._images) == 1

        o71 = wb_out["様式-7-1_進行性確認（施設及び変状状況）"]
        assert o71["E3"].value == "27日08月26年"
        assert o71["L3"].value == "17日06月25年"  # shifted from 今回調査 -> 前回調査!
        assert len(o71._images) == 2  # 1 shifted previous + 1 new current!

        o72 = wb_out["様式-7-2_進行性確認 （施設周辺状況)"]
        assert o72["E3"].value == "27日08月26年"
        assert o72["L3"].value == "17日06月25年"
        assert len(o72._images) == 2
        wb_out.close()

        print("ALL END-TO-END TESTS PASSED!")


if __name__ == "__main__":
    test_full_pipeline()
