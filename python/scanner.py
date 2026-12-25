"""
WinterFrames - Folder Scanner, Facility Pairing, EXIF & Excel Metadata Extractor
"""
from __future__ import annotations

import datetime
import os
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from dataclasses import dataclass, asdict
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from PIL import Image, ExifTags

IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"}
EXCEL_EXTS = {".xlsm", ".xlsx"}


def normalize_text(text: str) -> str:
    """Normalize Japanese full-width/half-width text for resilient matching."""
    return unicodedata.normalize("NFKC", text or "").strip()


def extract_facility_code(folder_name: str) -> Optional[str]:
    """
    Extract leading numeric facility ID from folder names such as:
    '039-00_二又砂防堰堤' -> '039'
    '039-00二又砂防堰堤'  -> '039'
    '041_新地砂防堰堤'    -> '041'
    '138_広河原第一砂防堰堤_森1109' -> '138'
    """
    norm = normalize_text(folder_name)
    m = re.match(r"^(\d{1,5})(?:[-_]\d+)?", norm)
    if m:
        # Canonicalize by stripping leading zeros for comparison, keep raw digits too
        return str(int(m.group(1)))
    return None


def extract_facility_name_core(folder_name: str) -> str:
    """Extract core Japanese facility name without code prefix or inspector/date suffixes."""
    norm = normalize_text(folder_name)
    # Strip leading code like 039-00_ or 041_ or 043-00
    norm = re.sub(r"^\d{1,5}(?:-\d+)?[\s_]*", "", norm)
    # Strip trailing inspector/date suffix like _川崎260716 or _森1109
    norm = re.sub(r"[_＿\s]+[^\s_＿]*\d{4,}$", "", norm)
    # Remove remaining whitespace and underscores
    norm = re.sub(r"[\s_＿\-]+", "", norm)
    return norm


def parse_photo_filename(filename: str) -> Tuple[Optional[int], str, str]:
    """
    Parse structured old photo filename such as:
    '0_全景.JPG' -> (0, '全景', '全景')
    '3_副堰堤右岸袖部.JPG' -> (3, '3', '副堰堤右岸袖部')
    '14_銘板状況.JPG' -> (14, '14', '銘板状況')
    """
    stem = Path(filename).stem
    norm = normalize_text(stem)
    m = re.match(r"^(\d+)[_\-\s]+(.*)$", norm)
    if m:
        num = int(m.group(1))
        caption = m.group(2).strip()
        label = "全景" if num == 0 and ("全景" in caption or caption == "") else str(num)
        return num, label, caption
    if "全景" in norm:
        return 0, "全景", norm
    return None, norm, norm


def list_images(folder: Path, recursive: bool = False, exclude_patrol: bool = True) -> List[Path]:
    """List image files in a folder, optionally excluding 巡視 (patrol) subfolders."""
    if not folder or not folder.is_dir():
        return []
    images: List[Path] = []
    if recursive:
        for root, dirs, files in os.walk(folder):
            if exclude_patrol:
                dirs[:] = [d for d in dirs if "巡視" not in d]
            for f in sorted(files):
                if f.startswith("~$") or f.startswith("."):
                    continue
                p = Path(root) / f
                if p.suffix.lower() in IMAGE_EXTS:
                    images.append(p)
    else:
        for p in sorted(folder.iterdir()):
            if p.is_file() and not p.name.startswith("~$") and not p.name.startswith("."):
                if p.suffix.lower() in IMAGE_EXTS:
                    images.append(p)
    return images


def find_year_dir(facility_dir: Path) -> Path:
    """
    Find year subfolder such as R07, R06, R08 inside a facility folder.
    If none exists (files are directly inside facility_dir), return facility_dir.
    """
    year_dirs: List[Path] = []
    for p in sorted(facility_dir.iterdir()):
        if p.is_dir():
            norm = normalize_text(p.name)
            if re.match(r"^[RrHh]\d{1,2}$", norm):
                year_dirs.append(p)
    if year_dirs:
        return year_dirs[-1]
    return facility_dir


def find_excel_file(search_dir: Path) -> Optional[Path]:
    """Find the primary .xlsm (preferred) or .xlsx file inside search_dir."""
    xlsm_files: List[Path] = []
    xlsx_files: List[Path] = []
    for p in sorted(search_dir.iterdir()):
        if not p.is_file() or p.name.startswith("~$"):
            continue
        ext = p.suffix.lower()
        if ext == ".xlsm":
            xlsm_files.append(p)
        elif ext == ".xlsx":
            xlsx_files.append(p)
    if xlsm_files:
        return xlsm_files[0]
    if xlsx_files:
        return xlsx_files[0]
    return None


def find_photo_folders(year_dir: Path) -> Tuple[Optional[Path], Optional[Path], Optional[Path]]:
    """
    Locate (photo_root_dir, form6_1_dir, form6_2_dir) inside a facility's year folder.
    Example:
      photo_root_dir: 039-00_二又砂防堰堤（点検写真）
      form6_1_dir:    様式6-1_施設及び変状状況
      form6_2_dir:    様式6-2_施設周辺状況
    """
    photo_root: Optional[Path] = None
    form6_1: Optional[Path] = None
    form6_2: Optional[Path] = None

    # Candidate directories at depth 1
    subdirs = [p for p in sorted(year_dir.iterdir()) if p.is_dir()]
    for d in subdirs:
        norm = normalize_text(d.name)
        if "点検写真" in norm:
            photo_root = d
            break

    # If not named 点検写真, search for any subdir containing 様式6-1 or 様式6-2
    search_roots = [photo_root] if photo_root else subdirs + [year_dir]
    for root in search_roots:
        if not root or not root.is_dir():
            continue
        for child in sorted(root.iterdir()):
            if not child.is_dir():
                continue
            norm = normalize_text(child.name).replace(" ", "")
            if re.search(r"様式[-]?6[-]1", norm) or "施設及び変状状況" in norm:
                form6_1 = child
                if photo_root is None and root != year_dir:
                    photo_root = root
            elif re.search(r"様式[-]?6[-]2", norm) or "施設周辺状況" in norm:
                form6_2 = child
                if photo_root is None and root != year_dir:
                    photo_root = root
        if form6_1 or form6_2:
            break

    return photo_root, form6_1, form6_2


def extract_exif_datetime_summary(image_paths: List[Path]) -> Dict[str, str]:
    """
    Read EXIF DateTimeOriginal from new year photos to suggest inspection date & start/end time.
    """
    timestamps: List[Tuple[str, str]] = []
    # Sample up to 60 images for speed
    for p in image_paths[:60]:
        try:
            with Image.open(p) as img:
                exif = img.getexif()
                if not exif:
                    continue
                # 36867 = DateTimeOriginal, 306 = DateTime
                dt_str = exif.get(36867) or exif.get(306)
                if not dt_str:
                    # Try Exif IFD
                    try:
                        exif_ifd = exif.get_ifd(0x8769)
                        dt_str = exif_ifd.get(36867) or exif_ifd.get(36868)
                    except Exception:
                        pass
                if dt_str and isinstance(dt_str, str):
                    m = re.match(r"(\d{4}):(\d{2}):(\d{2})\s+(\d{2}):(\d{2})", dt_str.strip())
                    if m:
                        date_iso = f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
                        time_hm = f"{m.group(4)}:{m.group(5)}"
                        timestamps.append((date_iso, time_hm))
        except Exception:
            continue

    if not timestamps:
        return {"date_iso": "", "start_time": "", "end_time": ""}

    # Pick the most frequent date
    date_counts = Counter(d for d, _ in timestamps)
    best_date = date_counts.most_common(1)[0][0]
    times = sorted(t for d, t in timestamps if d == best_date)
    return {
        "date_iso": best_date,
        "start_time": times[0] if times else "",
        "end_time": times[-1] if times else "",
    }


def extract_excel_metadata(excel_path: Optional[Path]) -> Dict[str, Any]:
    """
    Quickly inspect an .xlsm/.xlsx file using openpyxl read_only mode to extract:
    - 地整 (bureau)
    - 事務所 (office)
    - 点検種別 (inspection_type)
    - 点検手法 (inspection_method)
    - 点検年月日 (old_date)
    - 点検時刻 (old_start_time, old_end_time)
    - 点検者 (inspectors)
    - Sheet names present (6-1, 6-2, 7-1, 7-2)
    """
    result: Dict[str, Any] = {
        "bureau": "",
        "office": "",
        "inspection_type": "定期点検",
        "inspection_method": "人力点検",
        "old_date": "",
        "old_start_time": "",
        "old_end_time": "",
        "inspectors": "",
        "sheets_found": [],
    }
    if not excel_path or not excel_path.is_file():
        return result

    try:
        import openpyxl
    except ImportError:
        return _extract_excel_metadata_stdlib(excel_path, result)

    try:
        wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
        sheet_names = list(wb.sheetnames)
        result["sheets_found"] = sheet_names

        # Pick 様式-4 (source of truth) or 様式-6-1 first if available
        target_sheets = []
        for s in sheet_names:
            norm = normalize_text(s).replace(" ", "")
            if "様式-4" in norm or "様式4" in norm:
                target_sheets.insert(0, s)
            elif "6-1" in norm or "6－1" in s:
                target_sheets.append(s)
            elif "6-2" in norm or "7-1" in norm:
                target_sheets.append(s)
        if not target_sheets and sheet_names:
            target_sheets = sheet_names[:3]

        def _fmt_excel_time(val: Any) -> str:
            if isinstance(val, (int, float)) and 0.0 <= float(val) < 1.0:
                total_min = int(round(float(val) * 24 * 60))
                h, m = divmod(total_min, 60)
                return f"{h:02d}:{m:02d}"
            if hasattr(val, "hour") and hasattr(val, "minute"):
                return f"{val.hour:02d}:{val.minute:02d}"
            return str(val).strip()

        def _fmt_excel_date(val: Any) -> str:
            if hasattr(val, "year") and hasattr(val, "month") and hasattr(val, "day"):
                return f"{val.year:04d}-{val.month:02d}-{val.day:02d}"
            return str(val).strip()

        label_map = {
            "地整": "bureau",
            "事務所": "office",
            "点検種別": "inspection_type",
            "点検手法": "inspection_method",
            "点検年月日": "old_date",
            "点検者": "inspectors",
        }

        for sname in target_sheets:
            ws = wb[sname]
            found_any = False
            for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=25, max_col=40, values_only=True), start=1):
                for c_idx, val in enumerate(row):
                    if val is None:
                        continue
                    text = normalize_text(str(val)).replace(" ", "")
                    if text in label_map:
                        # Look right for the first non-empty cell
                        for nxt in row[c_idx + 1 : c_idx + 8]:
                            if nxt is not None and str(nxt).strip() != "":
                                key = label_map[text]
                                result[key] = _fmt_excel_date(nxt) if key == "old_date" else str(nxt).strip()
                                found_any = True
                                break
                    elif text == "点検時刻":
                        # Expect e.g. 0.46875, '～', 0.4930555... OR '16時10分', '～', '17時40分'
                        vals = [x for x in row[c_idx + 1 : c_idx + 10] if x is not None and str(x).strip() != ""]
                        time_parts = [_fmt_excel_time(v) for v in vals if str(v).strip() not in ("～", "~", "-", "−")]
                        if len(time_parts) >= 1:
                            result["old_start_time"] = time_parts[0]
                            found_any = True
                        if len(time_parts) >= 2:
                            result["old_end_time"] = time_parts[1]
            if found_any:
                break
        wb.close()
    except Exception as e:
        result["error"] = str(e)

    return result


def _col_letters_to_idx(letters: str) -> int:
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _extract_excel_metadata_stdlib(excel_path: Path, result: Dict[str, Any]) -> Dict[str, Any]:
    """Pure-stdlib (.zip + XML) fallback for reading Excel metadata when openpyxl is not installed."""
    ns_main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    ns_rel = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

    def _fmt_time(val: Any) -> str:
        try:
            fv = float(val)
            if 0.0 <= fv < 1.0:
                total_min = int(round(fv * 24 * 60))
                h, m = divmod(total_min, 60)
                return f"{h:02d}:{m:02d}"
        except (TypeError, ValueError):
            pass
        return str(val).strip()

    def _fmt_date(val: Any) -> str:
        try:
            fv = float(val)
            if fv > 20000:
                dt = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=int(fv))
                return f"{dt.year:04d}-{dt.month:02d}-{dt.day:02d}"
        except (TypeError, ValueError):
            pass
        return str(val).strip()

    label_map = {
        "地整": "bureau",
        "事務所": "office",
        "点検種別": "inspection_type",
        "点検手法": "inspection_method",
        "点検年月日": "old_date",
        "点検者": "inspectors",
    }

    try:
        with zipfile.ZipFile(excel_path, "r") as zf:
            names = set(zf.namelist())
            if "xl/workbook.xml" not in names:
                return result

            # 1) Map rId -> target path
            rel_map: Dict[str, str] = {}
            if "xl/_rels/workbook.xml.rels" in names:
                rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
                for rel in rels_root:
                    rid = rel.attrib.get("Id", "")
                    tgt = rel.attrib.get("Target", "").lstrip("/")
                    if tgt and not tgt.startswith("xl/"):
                        tgt = f"xl/{tgt}"
                    if rid and tgt:
                        rel_map[rid] = tgt

            # 2) Read sheet names & targets
            wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
            sheet_entries: List[Tuple[str, str]] = []
            for sh in wb_root.iter(f"{ns_main}sheet"):
                sname = sh.attrib.get("name", "")
                rid = sh.attrib.get(f"{ns_rel}id", "")
                if sname:
                    sheet_entries.append((sname, rel_map.get(rid, "")))

            sheet_names = [s for s, _ in sheet_entries]
            result["sheets_found"] = sheet_names

            # 3) Read shared strings if present
            shared_strings: List[str] = []
            if "xl/sharedStrings.xml" in names:
                ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
                for si in ss_root.findall(f"{ns_main}si"):
                    parts = [t.text or "" for t in si.iter(f"{ns_main}t")]
                    shared_strings.append("".join(parts))

            # 4) Prioritize 様式-4, 6-1, 6-2, 7-1
            sheet_target_map = dict(sheet_entries)
            target_sheets: List[str] = []
            for s in sheet_names:
                norm = normalize_text(s).replace(" ", "")
                if "様式-4" in norm or "様式4" in norm:
                    target_sheets.insert(0, s)
                elif "6-1" in norm or "6－1" in s:
                    target_sheets.append(s)
                elif "6-2" in norm or "7-1" in norm:
                    target_sheets.append(s)
            if not target_sheets and sheet_names:
                target_sheets = sheet_names[:3]

            for sname in target_sheets:
                target_xml = sheet_target_map.get(sname, "")
                if not target_xml or target_xml not in names:
                    continue
                ws_root = ET.fromstring(zf.read(target_xml))
                grid: List[List[Any]] = [[None] * 40 for _ in range(25)]
                for row_el in ws_root.iter(f"{ns_main}row"):
                    r_attr = row_el.attrib.get("r")
                    if r_attr and int(r_attr) > 25:
                        continue
                    for c_el in row_el.findall(f"{ns_main}c"):
                        ref = c_el.attrib.get("r", "")
                        m = re.match(r"^([A-Za-z]+)(\d+)$", ref)
                        if not m:
                            continue
                        r_idx = int(m.group(2)) - 1
                        c_idx = _col_letters_to_idx(m.group(1))
                        if not (0 <= r_idx < 25 and 0 <= c_idx < 40):
                            continue
                        ctype = c_el.attrib.get("t", "")
                        val: Any = None
                        if ctype == "inlineStr":
                            val = "".join(t.text or "" for t in c_el.iter(f"{ns_main}t"))
                        else:
                            v_el = c_el.find(f"{ns_main}v")
                            if v_el is not None and v_el.text is not None:
                                if ctype == "s":
                                    idx = int(v_el.text)
                                    val = shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
                                else:
                                    val = v_el.text
                        grid[r_idx][c_idx] = val

                found_any = False
                for row in grid:
                    for c_idx, val in enumerate(row):
                        if val is None:
                            continue
                        text = normalize_text(str(val)).replace(" ", "")
                        if text in label_map:
                            for nxt in row[c_idx + 1 : c_idx + 8]:
                                if nxt is not None and str(nxt).strip() != "":
                                    key = label_map[text]
                                    result[key] = _fmt_date(nxt) if key == "old_date" else str(nxt).strip()
                                    found_any = True
                                    break
                        elif text == "点検時刻":
                            vals = [x for x in row[c_idx + 1 : c_idx + 10] if x is not None and str(x).strip() != ""]
                            time_parts = [_fmt_time(v) for v in vals if str(v).strip() not in ("～", "~", "-", "−")]
                            if len(time_parts) >= 1:
                                result["old_start_time"] = time_parts[0]
                                found_any = True
                            if len(time_parts) >= 2:
                                result["old_end_time"] = time_parts[1]
                if found_any:
                    break
    except Exception as e:
        result["error"] = str(e)

    return result


def scan_workspace(
    old_root_str: str,
    new_root_str: str,
    include_subfolders_new: bool = False,
    exclude_patrol: bool = True,
    progress_cb: Optional[Any] = None,
) -> Dict[str, Any]:
    """
    Scan both old-year root and new-year root folders, pair facilities automatically,
    and collect all metadata, Excel paths, and photo lists.
    """
    old_root = Path(old_root_str)
    new_root = Path(new_root_str)

    if not old_root.is_dir():
        raise ValueError(f"Old year folder does not exist: {old_root_str}")
    if not new_root.is_dir():
        raise ValueError(f"New year folder does not exist: {new_root_str}")

    old_dirs = [p for p in sorted(old_root.iterdir()) if p.is_dir() and not p.name.startswith(".")]
    new_dirs = [p for p in sorted(new_root.iterdir()) if p.is_dir() and not p.name.startswith(".")]

    # Index new_dirs for pairing
    new_dir_info = []
    for nd in new_dirs:
        new_dir_info.append({
            "path": nd,
            "name": nd.name,
            "code": extract_facility_code(nd.name),
            "core": extract_facility_name_core(nd.name),
        })

    used_new_paths = set()
    facilities = []
    total_old = max(1, len(old_dirs))

    for idx, od in enumerate(old_dirs):
        if progress_cb:
            pct = int(((idx) / total_old) * 90) + 5
            progress_cb(pct, f"[{idx + 1}/{len(old_dirs)}] Scanning {od.name}...")
        o_code = extract_facility_code(od.name)
        o_core = extract_facility_name_core(od.name)

        # Find best matching new directory
        best_new = None
        best_score = -1.0
        for ni in new_dir_info:
            if ni["path"] in used_new_paths:
                continue
            score = 0.0
            if o_code and ni["code"] and o_code == ni["code"]:
                score += 1.0
            if o_core and ni["core"]:
                score += SequenceMatcher(None, o_core, ni["core"]).ratio()
            if score > best_score:
                best_score = score
                best_new = ni

        matched_new_path: Optional[Path] = None
        pair_confidence = 0.0
        if best_new is not None and best_score >= 0.75:
            matched_new_path = best_new["path"]
            used_new_paths.add(matched_new_path)
            pair_confidence = min(1.0, best_score / 2.0) if (o_code and best_new["code"]) else best_score

        year_dir = find_year_dir(od)
        excel_file = find_excel_file(year_dir)
        photo_root, form6_1_dir, form6_2_dir = find_photo_folders(year_dir)

        old_photos_6_1 = []
        if form6_1_dir:
            for img_p in list_images(form6_1_dir, recursive=False):
                num, label, caption = parse_photo_filename(img_p.name)
                old_photos_6_1.append({
                    "path": str(img_p),
                    "filename": img_p.name,
                    "category": "6-1",
                    "photo_number": num,
                    "photo_label": label,
                    "caption": caption,
                })

        old_photos_6_2 = []
        if form6_2_dir:
            for img_p in list_images(form6_2_dir, recursive=False):
                num, label, caption = parse_photo_filename(img_p.name)
                old_photos_6_2.append({
                    "path": str(img_p),
                    "filename": img_p.name,
                    "category": "6-2",
                    "photo_number": num,
                    "photo_label": label,
                    "caption": caption,
                })

        new_images: List[Path] = []
        if matched_new_path:
            new_images = list_images(
                matched_new_path,
                recursive=include_subfolders_new,
                exclude_patrol=exclude_patrol,
            )

        exif_summary = extract_exif_datetime_summary(new_images)
        excel_meta = extract_excel_metadata(excel_file)

        facilities.append({
            "id": od.name,
            "old_folder_name": od.name,
            "old_folder_path": str(od),
            "year_folder_name": year_dir.name if year_dir != od else "",
            "year_folder_path": str(year_dir),
            "excel_path": str(excel_file) if excel_file else "",
            "excel_name": excel_file.name if excel_file else "",
            "photo_root_path": str(photo_root) if photo_root else "",
            "form6_1_dir": str(form6_1_dir) if form6_1_dir else "",
            "form6_2_dir": str(form6_2_dir) if form6_2_dir else "",
            "old_photos_6_1": old_photos_6_1,
            "old_photos_6_2": old_photos_6_2,
            "old_photo_count": len(old_photos_6_1) + len(old_photos_6_2),
            "new_folder_name": matched_new_path.name if matched_new_path else "",
            "new_folder_path": str(matched_new_path) if matched_new_path else "",
            "pair_confidence": round(pair_confidence, 3),
            "new_photos": [str(p) for p in new_images],
            "new_photo_count": len(new_images),
            "exif_suggested": exif_summary,
            "excel_metadata": excel_meta,
            "selected": bool(matched_new_path and excel_file and (len(old_photos_6_1) + len(old_photos_6_2) > 0)),
        })

    available_new_folders = [
        {"name": nd.name, "path": str(nd)} for nd in new_dirs
    ]

    return {
        "old_root": str(old_root),
        "new_root": str(new_root),
        "facilities": facilities,
        "available_new_folders": available_new_folders,
    }
