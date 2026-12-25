"""
WinterFrames - Non-Destructive Output Generator & Excel (.xlsm) Automation Engine
- Copies last year's facility folder intact into a new Generated folder.
- Places matched new-year photos into 様式6-1_施設及び変状状況 and 様式6-2_施設周辺状況
  using the exact structured old filenames.
- Updates the copied .xlsm workbook:
    1) Header metadata (地整, 事務所, 点検種別, 点検手法, 点検年月日, 点検時刻, 点検者)
    2) 様式-6-1_写真帳（施設及び変状状況）: inserts new photos by photo number (0/全景, 1, 2, 3...)
    3) 様式-6-2_写真帳 (施設周辺状況): inserts new photos by photo number (1, 2, 3...)
    4) 様式-7-1_進行性確認（施設及び変状状況）: shifts 今回調査 (date + photo) -> 前回調査,
       and pastes new 6-1 photo matching each row's 写真番号 into 今回調査
    5) 様式-7-2_進行性確認 （施設周辺状況): same shift + paste from 6-2 photos
Supports Windows Excel COM (primary, preserves 100% of .xlsm VBA/formatting) and
openpyxl (fallback & cross-platform testing).
"""
from __future__ import annotations

import datetime
import io
import os
import re
import shutil
import sys
import tempfile
import unicodedata
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from PIL import Image, ImageOps


def normalize_text(text: str) -> str:
    return unicodedata.normalize("NFKC", text or "").strip()


def parse_date_obj(date_iso: str) -> Optional[datetime.datetime]:
    """Parse '2026-06-17' -> datetime(2026, 6, 17, 0, 0) for real Excel date cells."""
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})$", (date_iso or "").strip())
    if not m:
        return None
    return datetime.datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))


def parse_time_fraction(time_hm: str) -> Optional[float]:
    """Parse '16:10' or '16時10分' -> Excel time serial fraction (0.0 .. <1.0)."""
    t = normalize_text(time_hm or "")
    m = re.match(r"^(\d{1,2})[:時](\d{1,2})", t)
    if not m:
        return None
    h, mi = int(m.group(1)), int(m.group(2))
    if 0 <= h <= 23 and 0 <= mi <= 59:
        return (h * 60 + mi) / 1440.0
    return None


def format_reiwa_date(date_iso: str) -> str:
    """Convert '2026-06-17' -> '2026(令和8)年6月17日'."""
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})$", (date_iso or "").strip())
    if not m:
        return date_iso or ""
    year, month, day = int(m.group(1)), int(m.group(2)), int(m.group(3))
    reiwa = year - 2018
    era_str = f"令和{reiwa}" if reiwa >= 1 else f"平成{year - 1988}"
    return f"{year}({era_str})年{month}月{day}日"


def format_short_jp_date(date_iso: str) -> str:
    """Convert '2026-06-17' -> '17日06月26年' (used in 様式-7-1 / 様式-7-2 日時)."""
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})$", (date_iso or "").strip())
    if not m:
        return date_iso or ""
    year, month, day = int(m.group(1)), int(m.group(2)), int(m.group(3))
    return f"{day:02d}日{month:02d}月{year % 100:02d}年"


def format_jp_time(time_hm: str) -> str:
    """Convert '16:10' -> '16時10分' (passes through if already formatted)."""
    t = (time_hm or "").strip()
    if not t:
        return ""
    if "時" in t:
        return t
    m = re.match(r"^(\d{1,2}):(\d{1,2})$", t)
    if m:
        return f"{int(m.group(1))}時{int(m.group(2)):02d}分"
    return t


def prepare_excel_image(src_path: str, temp_dir: Path, max_dim: int = 1600) -> str:
    """
    Correct EXIF orientation and create a crisp, Excel-friendly JPEG copy in temp_dir
    so the .xlsm file stays fast and compact while original photos remain full-res.
    """
    src = Path(src_path)
    out_path = temp_dir / f"excel_{abs(hash(str(src)))}_{src.stem}.jpg"
    if out_path.is_file():
        return str(out_path)
    with Image.open(src) as img:
        img = ImageOps.exif_transpose(img).convert("RGB")
        w, h = img.size
        if max(w, h) > max_dim:
            scale = max_dim / float(max(w, h))
            img = img.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.Resampling.LANCZOS)
        img.save(out_path, format="JPEG", quality=88, optimize=True)
    return str(out_path)


def _match_sheet_kind(sheet_name: str) -> Optional[str]:
    norm = normalize_text(sheet_name).replace(" ", "").replace("　", "")
    # Only match primary form sheets starting with 様式 (skip Copy6-1, 前回点検情報（様式7-1）, etc.)
    if not norm.startswith("様式"):
        return None
    if re.match(r"^様式-?4(?:\D|$)", norm):
        return "4"
    if re.match(r"^様式-?6-1", norm):
        return "6-1"
    if re.match(r"^様式-?6-2", norm):
        return "6-2"
    if re.match(r"^様式-?7-1", norm):
        return "7-1"
    if re.match(r"^様式-?7-2", norm):
        return "7-2"
    return None


def _normalize_photo_key(val: Any) -> Optional[str]:
    """
    Normalize a cell value in a 写真番号 slot into a canonical lookup key:
    '全景' -> '0', 0 -> '0', '3' -> '3', 14.0 -> '14', '写真14' -> '14'
    """
    if val is None:
        return None
    s = normalize_text(str(val)).replace(" ", "")
    if not s:
        return None
    if "全景" in s:
        return "0"
    m = re.match(r"^(?:写真)?(\d+)(?:\.0+)?$", s)
    if m:
        return str(int(m.group(1)))
    return None


def _build_photo_lookup(matches: List[Dict[str, Any]], category: str, dst_dir: Optional[Path]) -> Dict[str, str]:
    """
    Build lookup map { '0': '/path/to/0_全景.JPG', '1': '/path/to/1_....JPG', ... }
    pointing to the newly generated photo files in dst_dir.
    """
    lookup: Dict[str, str] = {}
    for m in matches:
        if m.get("category") != category:
            continue
        if m.get("action") == "skip":
            continue
        fname = m.get("old_filename", "")
        if not fname:
            continue
        # Resolve target file path inside generated folder
        if dst_dir and (dst_dir / fname).is_file():
            img_path = str(dst_dir / fname)
        elif m.get("matched_new_path") and Path(m["matched_new_path"]).is_file():
            img_path = m["matched_new_path"]
        else:
            continue

        num = m.get("photo_number")
        if num is not None:
            lookup[str(int(num))] = img_path
        label = _normalize_photo_key(m.get("photo_label"))
        if label is not None:
            lookup[label] = img_path
    return lookup


# ==============================================================================
# ENGINE 1: WINDOWS EXCEL COM (PRIMARY - 100% .xlsm VBA & FORMAT PRESERVATION)
# ==============================================================================

def _com_fit_rect(
    img_w: float,
    img_h: float,
    box_left: float,
    box_top: float,
    box_w: float,
    box_h: float,
    pad: float = 4.0,
) -> Tuple[float, float, float, float]:
    avail_w = max(10.0, box_w - 2 * pad)
    avail_h = max(10.0, box_h - 2 * pad)
    scale = min(avail_w / max(1.0, img_w), avail_h / max(1.0, img_h))
    new_w = img_w * scale
    new_h = img_h * scale
    new_left = box_left + (box_w - new_w) / 2.0
    new_top = box_top + (box_h - new_h) / 2.0
    return new_left, new_top, new_w, new_h


def _com_is_formula(cell: Any) -> bool:
    try:
        f = str(cell.Formula or "")
        return f.startswith("=")
    except Exception:
        return False


def _com_update_metadata_on_sheet(ws: Any, meta: Dict[str, str], is_source_sheet: bool = False) -> int:
    """
    Update 地整, 事務所, 点検種別, 点検手法, 点検年月日, 点検時刻, 点検者 on a COM worksheet.
    Preserves formulas on linked sheets (様式-6-1, 6-2, 7-1, 7-2) and writes native Excel
    date/time serials on the source sheet (様式-4_砂防設備点検個票) while shifting old T7 -> X36.
    """
    updated = 0
    date_obj = parse_date_obj(meta.get("inspection_date", ""))
    reiwa_date = format_reiwa_date(meta.get("inspection_date", ""))
    start_frac = parse_time_fraction(meta.get("start_time", ""))
    end_frac = parse_time_fraction(meta.get("end_time", ""))
    start_t = format_jp_time(meta.get("start_time", ""))
    end_t = format_jp_time(meta.get("end_time", ""))

    simple_map = {
        "地整": meta.get("bureau", ""),
        "事務所": meta.get("office", ""),
        "点検種別": meta.get("inspection_type", ""),
        "点検手法": meta.get("inspection_method", ""),
        "点検年月日": reiwa_date,
        "点検者": meta.get("inspectors", ""),
    }

    vals = ws.Range(ws.Cells(1, 1), ws.Cells(20, 35)).Value
    if not vals:
        return 0

    for r_i, row in enumerate(vals, start=1):
        for c_i, val in enumerate(row, start=1):
            if val is None:
                continue
            label = normalize_text(str(val)).replace(" ", "")
            if label in simple_map and simple_map[label]:
                cell = ws.Cells(r_i, c_i)
                merge_cols = cell.MergeArea.Columns.Count if cell.MergeCells else 1
                target_cell = ws.Cells(r_i, c_i + merge_cols)
                if target_cell.MergeCells:
                    target_cell = target_cell.MergeArea.Cells(1, 1)
                if _com_is_formula(target_cell):
                    continue
                if label == "点検年月日":
                    # On 様式-4, shift previous inspection date T7 -> X36 so 様式-7-1/7-2 前回調査 updates automatically!
                    if is_source_sheet and target_cell.Value is not None:
                        try:
                            ws.Range("X36").Value = target_cell.Value
                        except Exception:
                            pass
                    if date_obj is not None and (is_source_sheet or isinstance(target_cell.Value, datetime.datetime) or "ggge" in str(target_cell.NumberFormat or "")):
                        target_cell.Value = date_obj
                    else:
                        target_cell.Value = reiwa_date
                else:
                    target_cell.Value = simple_map[label]
                updated += 1
            elif label == "点検時刻" and (start_t or end_t):
                cell = ws.Cells(r_i, c_i)
                merge_cols = cell.MergeArea.Columns.Count if cell.MergeCells else 1
                c1 = c_i + merge_cols
                start_cell = ws.Cells(r_i, c1)
                if start_cell.MergeCells:
                    start_cell = start_cell.MergeArea.Cells(1, 1)
                if start_t and not _com_is_formula(start_cell):
                    if start_frac is not None and (is_source_sheet or isinstance(start_cell.Value, (int, float))):
                        start_cell.Value = start_frac
                    else:
                        start_cell.Value = start_t
                    updated += 1
                c1_span = ws.Cells(r_i, c1).MergeArea.Columns.Count if ws.Cells(r_i, c1).MergeCells else 1
                c_tilde = c1 + c1_span
                tilde_cell = ws.Cells(r_i, c_tilde)
                tilde_span = tilde_cell.MergeArea.Columns.Count if tilde_cell.MergeCells else 1
                c_end = c_tilde + tilde_span
                end_cell = ws.Cells(r_i, c_end)
                if end_cell.MergeCells:
                    end_cell = end_cell.MergeArea.Cells(1, 1)
                if end_t and not _com_is_formula(end_cell):
                    if end_frac is not None and (is_source_sheet or isinstance(end_cell.Value, (int, float))):
                        end_cell.Value = end_frac
                    else:
                        end_cell.Value = end_t
                    updated += 1
    return updated


def _com_shapes_in_box(ws: Any, left: float, top: float, right: float, bottom: float) -> List[Any]:
    """Return picture shapes whose center lies inside (left, top, right, bottom)."""
    found = []
    for shp in list(ws.Shapes):
        try:
            # 13 = msoPicture, 11 = msoLinkedPicture
            if shp.Type not in (13, 11):
                continue
            cx = shp.Left + shp.Width / 2.0
            cy = shp.Top + shp.Height / 2.0
            if left <= cx <= right and top <= cy <= bottom:
                found.append(shp)
        except Exception:
            continue
    return found


def _com_update_form6_sheet(
    ws: Any,
    photo_lookup: Dict[str, str],
    temp_dir: Path,
    log_cb: Callable[[str], None],
) -> int:
    """Update 様式-6-1 or 様式-6-2 photo slots by 写真番号."""
    used_rows = min(ws.UsedRange.Rows.Count + ws.UsedRange.Row, 1000)
    used_cols = min(ws.UsedRange.Columns.Count + ws.UsedRange.Column, 40)
    vals = ws.Range(ws.Cells(1, 1), ws.Cells(used_rows, used_cols)).Value
    if not vals:
        return 0

    # Find all 写真番号 header cells
    headers: List[Tuple[int, int, str]] = []
    for r_i, row in enumerate(vals, start=1):
        for c_i, val in enumerate(row, start=1):
            if val is None:
                continue
            txt = normalize_text(str(val)).replace(" ", "")
            if txt == "写真番号":
                cell = ws.Cells(r_i, c_i)
                span = cell.MergeArea.Columns.Count if cell.MergeCells else 1
                num_val = ws.Cells(r_i, c_i + span).Value
                key = _normalize_photo_key(num_val)
                if key is not None:
                    headers.append((r_i, c_i, key))

    if not headers:
        return 0

    header_cols = sorted(set(c for _, c, _ in headers))
    header_rows = sorted(set(r for r, _, _ in headers))

    pasted = 0
    for r_i, c_i, key in headers:
        if key not in photo_lookup:
            continue

        col_idx = header_cols.index(c_i)
        if col_idx + 1 < len(header_cols):
            end_col = header_cols[col_idx + 1] - 1
        else:
            col_width = (header_cols[1] - header_cols[0]) if len(header_cols) >= 2 else 13
            end_col = min(used_cols + 5, c_i + col_width - 1)

        # Bound strictly to standard 16-row photo frame (r+4 .. r+19) so page-break diagrams are never touched!
        next_rows = [hr for hr in header_rows if hr > r_i]
        end_row = min(next_rows[0] - 1, r_i + 19) if next_rows else (r_i + 19)
        box_start_row = min(end_row, r_i + 4)

        slot_left = float(ws.Cells(r_i, c_i).Left)
        slot_top = float(ws.Cells(r_i + 1, c_i).Top)
        slot_right = float(ws.Cells(r_i, end_col).Left + ws.Cells(r_i, end_col).Width)
        slot_bottom = float(ws.Cells(end_row, c_i).Top + ws.Cells(end_row, c_i).Height)

        box_left = slot_left + 4.0
        box_top = float(ws.Cells(box_start_row, c_i).Top) + 2.0
        box_w = max(40.0, slot_right - slot_left - 8.0)
        box_h = max(40.0, slot_bottom - box_top - 4.0)

        existing = _com_shapes_in_box(ws, slot_left, slot_top, slot_right, slot_bottom)
        if existing:
            ref = existing[0]
            box_left, box_top, box_w, box_h = float(ref.Left), float(ref.Top), float(ref.Width), float(ref.Height)
            for shp in existing:
                shp.Delete()

        img_file = prepare_excel_image(photo_lookup[key], temp_dir)
        with Image.open(img_file) as im:
            iw, ih = im.size
        nl, nt, nw, nh = _com_fit_rect(iw, ih, box_left, box_top, box_w, box_h, pad=2.0)
        ws.Shapes.AddPicture(
            Filename=os.path.abspath(img_file),
            LinkToFile=False,
            SaveWithDocument=True,
            Left=nl,
            Top=nt,
            Width=nw,
            Height=nh,
        )
        pasted += 1
        log_cb(f"  [{ws.Name}] Pasted photo #{key} -> {Path(photo_lookup[key]).name}")

    return pasted


def _com_update_form7_sheet(
    ws: Any,
    photo_lookup: Dict[str, str],
    new_date_iso: str,
    temp_dir: Path,
    log_cb: Callable[[str], None],
) -> int:
    """
    Update 様式-7-1 or 様式-7-2:
    1) Shift 今回調査 日時 -> 前回調査 日時, set new 今回調査 日時 (preserving formulas if linked to 様式-4).
    2) For each 写真番号 row present in the sheet:
       - Delete existing photo in 前回調査 box
       - Move existing photo from 今回調査 box -> 前回調査 box
       - Paste new matched photo (from 6-1 or 6-2) into 今回調査 box
    """
    used_rows = min(ws.UsedRange.Rows.Count + ws.UsedRange.Row, 800)
    used_cols = min(ws.UsedRange.Columns.Count + ws.UsedRange.Column, 45)
    vals = ws.Range(ws.Cells(1, 1), ws.Cells(used_rows, used_cols)).Value
    if not vals:
        return 0

    cur_col_start: Optional[int] = None
    cur_col_end: Optional[int] = None
    prev_col_start: Optional[int] = None
    prev_col_end: Optional[int] = None
    num_col: Optional[int] = None
    header_bottom_row = 1

    for r_i, row in enumerate(vals[:25], start=1):
        for c_i, val in enumerate(row, start=1):
            if val is None:
                continue
            txt = normalize_text(str(val)).replace(" ", "").replace("\n", "")
            if "写真番号" in txt and num_col is None:
                num_col = c_i
                cell = ws.Cells(r_i, c_i)
                span_r = cell.MergeArea.Rows.Count if cell.MergeCells else 1
                header_bottom_row = max(header_bottom_row, r_i + span_r - 1)
            elif "今回調査" in txt and cur_col_start is None:
                cur_col_start = c_i
                header_bottom_row = max(header_bottom_row, r_i)
            elif "前回調査" in txt and prev_col_start is None:
                prev_col_start = c_i
                header_bottom_row = max(header_bottom_row, r_i)

    if cur_col_start is None or prev_col_start is None:
        log_cb(f"  [{ws.Name}] Could not locate 今回調査 / 前回調査 columns; skipped.")
        return 0

    if num_col is None:
        num_col = 1

    cur_col_end = prev_col_start - 1
    col_span = max(4, prev_col_start - cur_col_start)
    prev_col_end = min(used_cols + 5, prev_col_start + col_span - 1)

    # Shift 日時 cells ONLY when they are NOT formulas (when linked to 様式-4!T7 / X36, 様式-4 already shifted them!)
    short_new_date = format_short_jp_date(new_date_iso)
    cur_date_cell = None
    prev_date_cell = None
    for r_i in range(1, min(25, used_rows + 1)):
        for c_i in range(cur_col_start, prev_col_end + 1):
            v = ws.Cells(r_i, c_i).Value
            if v is None:
                continue
            txt = normalize_text(str(v)).replace(" ", "")
            if txt == "日時":
                cell = ws.Cells(r_i, c_i)
                span = cell.MergeArea.Columns.Count if cell.MergeCells else 1
                val_cell = ws.Cells(r_i, c_i + span)
                if val_cell.MergeCells:
                    val_cell = val_cell.MergeArea.Cells(1, 1)
                if c_i < prev_col_start and cur_date_cell is None:
                    cur_date_cell = val_cell
                elif c_i >= prev_col_start and prev_date_cell is None:
                    prev_date_cell = val_cell

    if cur_date_cell is not None and prev_date_cell is not None:
        if not _com_is_formula(prev_date_cell):
            old_cur_date = cur_date_cell.Value
            if old_cur_date is not None and str(old_cur_date).strip() != "":
                prev_date_cell.Value = old_cur_date
        if not _com_is_formula(cur_date_cell) and short_new_date:
            cur_date_cell.Value = short_new_date
        log_cb(f"  [{ws.Name}] Verified/shifted 今回調査 -> 前回調査 date")

    row_entries: List[Tuple[int, int, str]] = []
    seen_rows = set()
    for r_i in range(header_bottom_row + 1, used_rows + 1):
        if r_i in seen_rows:
            continue
        cell = ws.Cells(r_i, num_col)
        v = cell.Value
        key = _normalize_photo_key(v)
        if key is not None:
            r_end = r_i + (cell.MergeArea.Rows.Count - 1) if cell.MergeCells else r_i
            for rr in range(r_i, r_end + 1):
                seen_rows.add(rr)
            row_entries.append((r_i, r_end, key))

    for idx in range(len(row_entries)):
        r_start, r_end, key = row_entries[idx]
        if r_end == r_start:
            if idx + 1 < len(row_entries):
                r_end = row_entries[idx + 1][0] - 1
            else:
                r_end = min(used_rows, r_start + 15)
            row_entries[idx] = (r_start, r_end, key)

    cur_left = float(ws.Cells(1, cur_col_start).Left)
    cur_right = float(ws.Cells(1, cur_col_end).Left + ws.Cells(1, cur_col_end).Width)
    prev_left = float(ws.Cells(1, prev_col_start).Left)
    prev_right = float(ws.Cells(1, prev_col_end).Left + ws.Cells(1, prev_col_end).Width)
    shift_dx = prev_left - cur_left

    updated = 0
    for r_start, r_end, key in row_entries:
        box_top = float(ws.Cells(r_start, cur_col_start).Top)
        box_bottom = float(ws.Cells(r_end, cur_col_start).Top + ws.Cells(r_end, cur_col_start).Height)
        box_h = max(30.0, box_bottom - box_top)

        prev_shapes = _com_shapes_in_box(ws, prev_left, box_top, prev_right, box_bottom)
        if prev_shapes:
            for shp in prev_shapes:
                shp.Delete()

        cur_shapes = _com_shapes_in_box(ws, cur_left, box_top, cur_right, box_bottom)
        cur_box = (cur_left + 4.0, box_top + 4.0, max(30.0, cur_right - cur_left - 8.0), max(30.0, box_h - 8.0))
        if cur_shapes:
            ref_c = cur_shapes[0]
            cur_box = (float(ref_c.Left), float(ref_c.Top), float(ref_c.Width), float(ref_c.Height))
            for shp in cur_shapes:
                shp.Left = shp.Left + shift_dx

        if key in photo_lookup:
            img_file = prepare_excel_image(photo_lookup[key], temp_dir)
            with Image.open(img_file) as im:
                iw, ih = im.size
            nl, nt, nw, nh = _com_fit_rect(iw, ih, cur_box[0], cur_box[1], cur_box[2], cur_box[3], pad=1.0)
            ws.Shapes.AddPicture(
                Filename=os.path.abspath(img_file),
                LinkToFile=False,
                SaveWithDocument=True,
                Left=nl,
                Top=nt,
                Width=nw,
                Height=nh,
            )
            updated += 1
            log_cb(f"  [{ws.Name}] Row #{key}: shifted 今回->前回 & pasted {Path(photo_lookup[key]).name}")
        else:
            log_cb(f"  [{ws.Name}] Row #{key}: shifted 今回->前回 (no new photo #{key})")

    return updated


def _process_excel_com(
    excel_path: Path,
    meta: Dict[str, str],
    lookup_6_1: Dict[str, str],
    lookup_6_2: Dict[str, str],
    temp_dir: Path,
    log_cb: Callable[[str], None],
) -> Dict[str, Any]:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    pythoncom.CoInitialize()
    excel = None
    wb = None
    stats = {"engine": "excel_com", "sheets_updated": [], "photos_pasted": 0}
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False

        wb = excel.Workbooks.Open(os.path.abspath(str(excel_path)), UpdateLinks=0, ReadOnly=False)

        # Pass 1: Update 様式-4_砂防設備点検個票 first so all formula-linked sheets inherit new metadata & T7->X36!
        for ws in wb.Worksheets:
            if _match_sheet_kind(ws.Name) == "4":
                log_cb(f"Updating source metadata sheet: {ws.Name}")
                _com_update_metadata_on_sheet(ws, meta, is_source_sheet=True)
                stats["sheets_updated"].append(ws.Name)

        # Pass 2: Update 様式-6-1, 6-2, 7-1, 7-2
        for ws in wb.Worksheets:
            kind = _match_sheet_kind(ws.Name)
            if kind in ("6-1", "6-2", "7-1", "7-2"):
                _com_update_metadata_on_sheet(ws, meta, is_source_sheet=False)
            if kind == "6-1":
                log_cb(f"Updating sheet: {ws.Name}")
                cnt = _com_update_form6_sheet(ws, lookup_6_1, temp_dir, log_cb)
                stats["photos_pasted"] += cnt
                stats["sheets_updated"].append(ws.Name)
            elif kind == "6-2":
                log_cb(f"Updating sheet: {ws.Name}")
                cnt = _com_update_form6_sheet(ws, lookup_6_2, temp_dir, log_cb)
                stats["photos_pasted"] += cnt
                stats["sheets_updated"].append(ws.Name)
            elif kind == "7-1":
                log_cb(f"Updating sheet: {ws.Name}")
                cnt = _com_update_form7_sheet(ws, lookup_6_1, meta.get("inspection_date", ""), temp_dir, log_cb)
                stats["photos_pasted"] += cnt
                stats["sheets_updated"].append(ws.Name)
            elif kind == "7-2":
                log_cb(f"Updating sheet: {ws.Name}")
                cnt = _com_update_form7_sheet(ws, lookup_6_2, meta.get("inspection_date", ""), temp_dir, log_cb)
                stats["photos_pasted"] += cnt
                stats["sheets_updated"].append(ws.Name)

        wb.Save()
        wb.Close(SaveChanges=False)
        wb = None
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    return stats


# ==============================================================================
# ENGINE 2: OPENPYXL FALLBACK (CROSS-PLATFORM & NO EXCEL LICENSE REQUIRED)
# ==============================================================================

def _openpyxl_merged_span(ws: Any, row: int, col: int) -> Tuple[int, int]:
    """Return (row_span, col_span) of merged range containing (row, col), or (1, 1)."""
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return (rng.max_row - rng.min_row + 1), (rng.max_col - rng.min_col + 1)
    return 1, 1


def _openpyxl_write_cell(ws: Any, row: int, col: int, value: Any) -> None:
    """Write value safely even if (row, col) is inside a merged cell."""
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            ws.cell(rng.min_row, rng.min_col).value = value
            return
    ws.cell(row, col).value = value


def _openpyxl_is_formula(ws: Any, row: int, col: int) -> bool:
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            v = ws.cell(rng.min_row, rng.min_col).value
            return isinstance(v, str) and v.startswith("=")
    v = ws.cell(row, col).value
    return isinstance(v, str) and v.startswith("=")


def _openpyxl_read_cell(ws: Any, row: int, col: int) -> Any:
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return ws.cell(rng.min_row, rng.min_col).value
    return ws.cell(row, col).value


def _openpyxl_update_metadata(ws: Any, meta: Dict[str, str], is_source_sheet: bool = False) -> int:
    updated = 0
    date_obj = parse_date_obj(meta.get("inspection_date", ""))
    reiwa_date = format_reiwa_date(meta.get("inspection_date", ""))
    start_frac = parse_time_fraction(meta.get("start_time", ""))
    end_frac = parse_time_fraction(meta.get("end_time", ""))
    start_t = format_jp_time(meta.get("start_time", ""))
    end_t = format_jp_time(meta.get("end_time", ""))

    simple_map = {
        "地整": meta.get("bureau", ""),
        "事務所": meta.get("office", ""),
        "点検種別": meta.get("inspection_type", ""),
        "点検手法": meta.get("inspection_method", ""),
        "点検年月日": reiwa_date,
        "点検者": meta.get("inspectors", ""),
    }

    for r in range(1, min(22, ws.max_row + 1)):
        for c in range(1, min(35, ws.max_column + 1)):
            v = ws.cell(r, c).value
            if v is None:
                continue
            label = normalize_text(str(v)).replace(" ", "")
            if label in simple_map and simple_map[label]:
                _, cspan = _openpyxl_merged_span(ws, r, c)
                tc = c + cspan
                if _openpyxl_is_formula(ws, r, tc):
                    continue
                if label == "点検年月日":
                    cur_v = _openpyxl_read_cell(ws, r, tc)
                    if is_source_sheet and cur_v is not None:
                        ws["X36"].value = cur_v
                    if date_obj is not None and (is_source_sheet or isinstance(cur_v, datetime.datetime)):
                        _openpyxl_write_cell(ws, r, tc, date_obj)
                    else:
                        _openpyxl_write_cell(ws, r, tc, reiwa_date)
                else:
                    _openpyxl_write_cell(ws, r, tc, simple_map[label])
                updated += 1
            elif label == "点検時刻" and (start_t or end_t):
                _, cspan = _openpyxl_merged_span(ws, r, c)
                c1 = c + cspan
                if start_t and not _openpyxl_is_formula(ws, r, c1):
                    cur_s = _openpyxl_read_cell(ws, r, c1)
                    if start_frac is not None and (is_source_sheet or isinstance(cur_s, (int, float))):
                        _openpyxl_write_cell(ws, r, c1, start_frac)
                    else:
                        _openpyxl_write_cell(ws, r, c1, start_t)
                    updated += 1
                _, c1_span = _openpyxl_merged_span(ws, r, c1)
                c_tilde = c1 + c1_span
                _, t_span = _openpyxl_merged_span(ws, r, c_tilde)
                c_end = c_tilde + t_span
                if end_t and not _openpyxl_is_formula(ws, r, c_end):
                    cur_e = _openpyxl_read_cell(ws, r, c_end)
                    if end_frac is not None and (is_source_sheet or isinstance(cur_e, (int, float))):
                        _openpyxl_write_cell(ws, r, c_end, end_frac)
                    else:
                        _openpyxl_write_cell(ws, r, c_end, end_t)
                    updated += 1
    return updated


def _openpyxl_anchor_pos(img: Any) -> Tuple[int, int]:
    """Return 1-indexed (row, col) of an openpyxl image anchor."""
    anchor = img.anchor
    if hasattr(anchor, "_from"):
        return int(anchor._from.row) + 1, int(anchor._from.col) + 1
    return 1, 1


def _openpyxl_add_image(ws: Any, img_path: str, row_1: int, col_1: int, width_px: int = 380, height_px: int = 260) -> None:
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.utils import get_column_letter

    xl_img = XLImage(img_path)
    with Image.open(img_path) as im:
        iw, ih = im.size
    scale = min(width_px / max(1, iw), height_px / max(1, ih))
    xl_img.width = max(40, int(iw * scale))
    xl_img.height = max(40, int(ih * scale))
    ws.add_image(xl_img, f"{get_column_letter(col_1)}{row_1}")


def _openpyxl_update_form6(ws: Any, photo_lookup: Dict[str, str], temp_dir: Path, log_cb: Callable[[str], None]) -> int:
    headers: List[Tuple[int, int, str]] = []
    for r in range(1, min(ws.max_row + 1, 1000)):
        for c in range(1, min(ws.max_column + 1, 40)):
            v = ws.cell(r, c).value
            if v is not None and normalize_text(str(v)).replace(" ", "") == "写真番号":
                _, cspan = _openpyxl_merged_span(ws, r, c)
                key = _normalize_photo_key(ws.cell(r, c + cspan).value)
                if key is not None:
                    headers.append((r, c, key))

    if not headers:
        return 0

    header_cols = sorted(set(c for _, c, _ in headers))
    header_rows = sorted(set(r for r, _, _ in headers))
    pasted = 0

    for r, c, key in headers:
        if key not in photo_lookup:
            continue
        col_idx = header_cols.index(c)
        end_col = (header_cols[col_idx + 1] - 1) if (col_idx + 1 < len(header_cols)) else (c + 12)
        next_rows = [hr for hr in header_rows if hr > r]
        # Bound strictly to standard 16-row photo frame (r+4 .. r+19) so page-break diagrams are never touched!
        end_row = min(next_rows[0] - 1, r + 19) if next_rows else (r + 19)

        kept = []
        target_r, target_c = r + 4, c
        for im in getattr(ws, "_images", []):
            ir, ic = _openpyxl_anchor_pos(im)
            if r <= ir <= end_row and c <= ic <= end_col:
                target_r, target_c = ir, ic
            else:
                kept.append(im)
        ws._images = kept

        img_file = prepare_excel_image(photo_lookup[key], temp_dir)
        _openpyxl_add_image(ws, img_file, target_r, target_c, width_px=400, height_px=270)
        pasted += 1
        log_cb(f"  [{ws.title}] Pasted photo #{key} -> {Path(photo_lookup[key]).name}")

    return pasted


def _openpyxl_update_form7(
    ws: Any,
    photo_lookup: Dict[str, str],
    new_date_iso: str,
    temp_dir: Path,
    log_cb: Callable[[str], None],
) -> int:
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.utils import get_column_letter

    cur_col_start: Optional[int] = None
    prev_col_start: Optional[int] = None
    num_col: Optional[int] = None
    header_bottom = 1

    for r in range(1, min(25, ws.max_row + 1)):
        for c in range(1, min(45, ws.max_column + 1)):
            v = ws.cell(r, c).value
            if v is None:
                continue
            txt = normalize_text(str(v)).replace(" ", "").replace("\n", "")
            if "写真番号" in txt and num_col is None:
                num_col = c
                rspan, _ = _openpyxl_merged_span(ws, r, c)
                header_bottom = max(header_bottom, r + rspan - 1)
            elif "今回調査" in txt and cur_col_start is None:
                cur_col_start = c
                header_bottom = max(header_bottom, r)
            elif "前回調査" in txt and prev_col_start is None:
                prev_col_start = c
                header_bottom = max(header_bottom, r)

    if cur_col_start is None or prev_col_start is None:
        return 0
    if num_col is None:
        num_col = 1

    cur_col_end = prev_col_start - 1
    prev_col_end = prev_col_start + max(4, prev_col_start - cur_col_start) - 1

    # Shift 日時 ONLY when not formula-driven by 様式-4
    short_new_date = format_short_jp_date(new_date_iso)
    cur_date_pos = None
    prev_date_pos = None
    for r in range(1, min(25, ws.max_row + 1)):
        for c in range(cur_col_start, prev_col_end + 1):
            v = ws.cell(r, c).value
            if v is not None and normalize_text(str(v)).replace(" ", "") == "日時":
                _, cspan = _openpyxl_merged_span(ws, r, c)
                if c < prev_col_start and cur_date_pos is None:
                    cur_date_pos = (r, c + cspan)
                elif c >= prev_col_start and prev_date_pos is None:
                    prev_date_pos = (r, c + cspan)

    if cur_date_pos and prev_date_pos:
        if not _openpyxl_is_formula(ws, *prev_date_pos):
            old_val = _openpyxl_read_cell(ws, *cur_date_pos)
            if old_val is not None and str(old_val).strip() != "":
                _openpyxl_write_cell(ws, prev_date_pos[0], prev_date_pos[1], old_val)
        if not _openpyxl_is_formula(ws, *cur_date_pos) and short_new_date:
            _openpyxl_write_cell(ws, cur_date_pos[0], cur_date_pos[1], short_new_date)
        log_cb(f"  [{ws.title}] Verified/shifted 今回調査 -> 前回調査 date")

    row_entries: List[Tuple[int, int, str]] = []
    seen = set()
    for r in range(header_bottom + 1, min(ws.max_row + 1, 800)):
        if r in seen:
            continue
        key = _normalize_photo_key(ws.cell(r, num_col).value)
        if key is not None:
            rspan, _ = _openpyxl_merged_span(ws, r, num_col)
            r_end = r + rspan - 1
            for rr in range(r, r_end + 1):
                seen.add(rr)
            row_entries.append((r, r_end, key))

    for idx in range(len(row_entries)):
        rs, re_row, key = row_entries[idx]
        if re_row == rs:
            re_row = (row_entries[idx + 1][0] - 1) if (idx + 1 < len(row_entries)) else min(ws.max_row, rs + 15)
            row_entries[idx] = (rs, re_row, key)

    updated = 0
    for rs, re_row, key in row_entries:
        kept = []
        shifted_imgs = []
        for im in getattr(ws, "_images", []):
            ir, ic = _openpyxl_anchor_pos(im)
            if rs <= ir <= re_row and prev_col_start <= ic <= prev_col_end:
                continue
            elif rs <= ir <= re_row and cur_col_start <= ic <= cur_col_end:
                try:
                    raw_bytes = im._data()
                    buf = io.BytesIO(raw_bytes)
                    new_prev = XLImage(buf)
                    new_prev.width = im.width
                    new_prev.height = im.height
                    shifted_imgs.append((new_prev, f"{get_column_letter(prev_col_start)}{ir}"))
                except Exception:
                    pass
            else:
                kept.append(im)
        ws._images = kept
        for new_prev, coord in shifted_imgs:
            ws.add_image(new_prev, coord)

        if key in photo_lookup:
            img_file = prepare_excel_image(photo_lookup[key], temp_dir)
            _openpyxl_add_image(ws, img_file, rs, cur_col_start, width_px=340, height_px=240)
            updated += 1
            log_cb(f"  [{ws.title}] Row #{key}: shifted 今回->前回 & pasted {Path(photo_lookup[key]).name}")

    return updated


def _process_excel_openpyxl(
    excel_path: Path,
    meta: Dict[str, str],
    lookup_6_1: Dict[str, str],
    lookup_6_2: Dict[str, str],
    temp_dir: Path,
    log_cb: Callable[[str], None],
) -> Dict[str, Any]:
    import openpyxl

    keep_vba = excel_path.suffix.lower() == ".xlsm"
    wb = openpyxl.load_workbook(excel_path, keep_vba=keep_vba)
    stats = {"engine": "openpyxl", "sheets_updated": [], "photos_pasted": 0}

    # Pass 1: Update 様式-4 source metadata sheet first
    for sname in wb.sheetnames:
        if _match_sheet_kind(sname) == "4":
            log_cb(f"Updating source metadata sheet: {sname}")
            _openpyxl_update_metadata(wb[sname], meta, is_source_sheet=True)
            stats["sheets_updated"].append(sname)

    # Pass 2: Update 様式-6-1, 6-2, 7-1, 7-2
    for sname in wb.sheetnames:
        ws = wb[sname]
        kind = _match_sheet_kind(sname)
        if kind in ("6-1", "6-2", "7-1", "7-2"):
            _openpyxl_update_metadata(ws, meta, is_source_sheet=False)
        if kind == "6-1":
            log_cb(f"Updating sheet: {sname}")
            stats["photos_pasted"] += _openpyxl_update_form6(ws, lookup_6_1, temp_dir, log_cb)
            stats["sheets_updated"].append(sname)
        elif kind == "6-2":
            log_cb(f"Updating sheet: {sname}")
            stats["photos_pasted"] += _openpyxl_update_form6(ws, lookup_6_2, temp_dir, log_cb)
            stats["sheets_updated"].append(sname)
        elif kind == "7-1":
            log_cb(f"Updating sheet: {sname}")
            stats["photos_pasted"] += _openpyxl_update_form7(ws, lookup_6_1, meta.get("inspection_date", ""), temp_dir, log_cb)
            stats["sheets_updated"].append(sname)
        elif kind == "7-2":
            log_cb(f"Updating sheet: {sname}")
            stats["photos_pasted"] += _openpyxl_update_form7(ws, lookup_6_2, meta.get("inspection_date", ""), temp_dir, log_cb)
            stats["sheets_updated"].append(sname)

    wb.save(excel_path)
    wb.close()
    return stats


# ==============================================================================
# PUBLIC FACILITY GENERATION PIPELINE
# ==============================================================================

def generate_facility_output(
    facility_job: Dict[str, Any],
    output_root_str: str,
    excel_engine: str = "auto",
    log_cb: Optional[Callable[[str], None]] = None,
) -> Dict[str, Any]:
    """
    Execute full non-destructive generation for one dam/facility:
    1) Copy entire old facility folder to output_root/<old_folder_name>
    2) Replace photos in copied 様式6-1 and 様式6-2 folders with matched new photos
       using the exact old filenames
    3) Update copied .xlsm workbook (metadata + 6-1 + 6-2 + 7-1 + 7-2)
    """
    def _log(msg: str):
        if log_cb:
            log_cb(msg)

    old_facility_dir = Path(facility_job["old_folder_path"])
    output_root = Path(output_root_str)
    output_root.mkdir(parents=True, exist_ok=True)

    dst_facility_dir = output_root / old_facility_dir.name
    _log(f"Copying base structure -> {dst_facility_dir}")
    if dst_facility_dir.exists():
        shutil.rmtree(dst_facility_dir)
    shutil.copytree(old_facility_dir, dst_facility_dir)

    # Map old paths -> copied paths inside dst_facility_dir
    def _rel_dst(old_subpath: str) -> Optional[Path]:
        if not old_subpath:
            return None
        rel = Path(old_subpath).relative_to(old_facility_dir)
        return dst_facility_dir / rel

    dst_6_1 = _rel_dst(facility_job.get("form6_1_dir", ""))
    dst_6_2 = _rel_dst(facility_job.get("form6_2_dir", ""))
    dst_excel = _rel_dst(facility_job.get("excel_path", ""))

    matches: List[Dict[str, Any]] = facility_job.get("matches", [])
    copied_photos = 0

    for cat, target_dir in (("6-1", dst_6_1), ("6-2", dst_6_2)):
        if not target_dir or not target_dir.is_dir():
            continue
        cat_matches = [m for m in matches if m.get("category") == cat]
        for m in cat_matches:
            old_fname = m.get("old_filename", "")
            action = m.get("action", "replace")
            new_src = m.get("matched_new_path", "")
            dst_file = target_dir / old_fname

            if action == "replace" and new_src and Path(new_src).is_file():
                # Copy full-resolution new photo under the exact old filename
                shutil.copy2(new_src, dst_file)
                copied_photos += 1
                _log(f"  [{cat}] {Path(new_src).name} -> {old_fname}")
            elif action == "skip":
                # Keep old photo untouched or remove? Keeping old prevents broken links; log clearly
                _log(f"  [{cat}] Kept original (unmatched/skipped): {old_fname}")

    lookup_6_1 = _build_photo_lookup(matches, "6-1", dst_6_1)
    lookup_6_2 = _build_photo_lookup(matches, "6-2", dst_6_2)
    meta = facility_job.get("metadata", {})

    excel_stats: Dict[str, Any] = {"engine": "none", "sheets_updated": [], "photos_pasted": 0}
    if dst_excel and dst_excel.is_file():
        _log(f"Opening Excel workbook: {dst_excel.name}")
        with tempfile.TemporaryDirectory(prefix="wf_excel_") as tmp_str:
            temp_dir = Path(tmp_str)
            use_com = (excel_engine == "com") or (excel_engine == "auto" and sys.platform == "win32")
            if use_com:
                try:
                    excel_stats = _process_excel_com(dst_excel, meta, lookup_6_1, lookup_6_2, temp_dir, _log)
                except Exception as exc:
                    _log(f"  Excel COM unavailable ({exc}); falling back to openpyxl engine...")
                    excel_stats = _process_excel_openpyxl(dst_excel, meta, lookup_6_1, lookup_6_2, temp_dir, _log)
            else:
                excel_stats = _process_excel_openpyxl(dst_excel, meta, lookup_6_1, lookup_6_2, temp_dir, _log)
    else:
        _log("Warning: No .xlsm/.xlsx file found for this facility.")

    return {
        "facility": old_facility_dir.name,
        "output_dir": str(dst_facility_dir),
        "excel_path": str(dst_excel) if dst_excel else "",
        "copied_photos": copied_photos,
        "excel_stats": excel_stats,
    }
