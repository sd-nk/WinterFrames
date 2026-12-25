# WinterFrames — Sabo Dam Inspection AI Photo Matcher & Excel Automator
# 砂防点検写真 AI自動仕分け・Excel点検台帳自動作成ツール

A fast, modern **C# (.NET 8 WPF)** desktop application with an **offline Python ML (`DINOv2-large-reg`) + Excel `.xlsm`** automation engine. Supports instant **English / 日本語** language switching.

## Key Features
1. **Non-Destructive Safe Output**: Never modifies your original Last Year or New Year folders. Copies the entire structure into a clean `Generated_Report_YYYYMMDD_HHMM` folder.
2. **Smart Facility Folder Pairing**: Automatically pairs Last Year folders (e.g., `039-00_二又砂防堰堤`) with New Year photo folders (e.g., `039-00二又砂防堰堤`, `043-00 砂川第一砂防堰堤_川崎260716`).
3. **Auto-Extracted vs User Input Metadata**:
   - Auto-extracts `地整`, `事務所`, `点検種別`, `点検手法` from last year's `.xlsm`.
   - Auto-suggests `点検年月日` and `点検時刻` from new year photo EXIF timestamps, with live Reiwa (`2026(令和8)年6月17日`) and Form 7 (`17日06月26年`) previews.
4. **Offline AI Photo Matching (`models/dinov2-large-reg`)**:
   - Runs 100% offline on **RTX 5090**, **RTX 3070**, or **any CPU**.
   - Simultaneously matches new photos across both `様式6-1_施設及び変状状況` and `様式6-2_施設周辺状況` using global optimal 1-to-1 Hungarian assignment + Top-5 candidate suggestions.
5. **Interactive Visual Review**:
   - Side-by-side comparison of Last Year Reference vs New Year Match.
   - 1-click Top-5 candidate swap + full **Browse All New Photos** visual gallery sorted by similarity.
6. **Automated `.xlsm` Workbook Updating** (Windows Excel COM primary + OpenXML fallback):
   - Updates metadata headers across sheets.
   - Replaces photos by `写真番号` (`0`/`全景`, `1`, `2`, `3`, ...) in `様式-6-1_写真帳（施設及び変状状況）` and `様式-6-2_写真帳 (施設周辺状況)`.
   - Shifts `今回調査` (date & photos) → `前回調査` and pastes new matched photos by `写真番号` into `様式-7-1_進行性確認（施設及び変状状況）` and `様式-7-2_進行性確認 （施設周辺状況)`.

## Quick Start (Windows)
1. **Place Offline Model**: Copy `model.safetensors`, `config.json`, `preprocessor_config.json` into `models\dinov2-large-reg\`.
2. **One-Time Python Setup**: Double-click `setup_python.bat` (installs `.venv` dependencies).
3. **Build Executable**: Double-click `start.bat` (deletes old `.exe` and compiles a fresh `dist\WinterFrames.exe`).
4. **Run Application**: Double-click `run.bat`.
