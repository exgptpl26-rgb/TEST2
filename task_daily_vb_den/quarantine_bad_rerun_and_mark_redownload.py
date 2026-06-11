from __future__ import annotations

import csv
import json
import os
import re
import shutil
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parent
VBDEN_ROOT = ROOT / "processed" / "VBSTC_PORTAL" / "NEW_PORTAL" / "VBDEN_26"
WORKBOOK_PATH = (
    ROOT
    / "processed"
    / "VBSTC_PORTAL"
    / "NEW_PORTAL"
    / "DS ho so can xu ly"
    / "14.05.26.vb den cho xu ly NEW PORTAL_mode1.xlsx"
)
BASELINE_AUDIT_CSV = (
    ROOT
    / "processed"
    / "VBSTC_PORTAL"
    / "NEW_PORTAL"
    / "DS ho so can xu ly"
    / "14.05.26.vb den cho xu ly NEW PORTAL_mode1_popup_guard_audit.csv"
)
REPORT_DIR = ROOT / "processed" / "logs"
QUARANTINE_ROOT = ROOT / "backup" / "vbden_redownload_quarantine"

MANUAL_SUSPICIOUS_FOLDERS = [
    VBDEN_ROOT
    / "Thue co so 4 - Thue Thanh pho Ho Chi Minh"
    / "501-TCS4-QLDN_415_29.04",
    VBDEN_ROOT
    / "Thue co so 4 - Thue Thanh pho Ho Chi Minh"
    / "502-TCS4-QLDN_441_29.04",
    VBDEN_ROOT
    / "Thue co so 4 - Thue Thanh pho Ho Chi Minh"
    / "505-TCS4-QLDN_422_08.05",
    VBDEN_ROOT
    / "Thue co so 4 - Thue Thanh pho Ho Chi Minh"
    / "1274-TCS4-QLDN_84_09.05",
    VBDEN_ROOT
    / "Thue co so 4 - Thue Thanh pho Ho Chi Minh"
    / "1307-TCS4-QLDN_101_09.05",
    VBDEN_ROOT
    / "Thue co so 4 - Thue Thanh pho Ho Chi Minh"
    / "1352-TCS4-QLDN_93_09.05",
    VBDEN_ROOT
    / "Thue co so 4 - Thue Thanh pho Ho Chi Minh"
    / "1355-TCS4-QLDN_95_09.05",
]


def extract_hyperlink_path(text: str) -> str:
    match = re.search(r'HYPERLINK\("([^"]+)"', str(text or ""))
    return match.group(1).strip() if match else ""


def load_baseline_folders() -> set[str]:
    folders: set[str] = set()
    with BASELINE_AUDIT_CSV.open("r", encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        for row in reader:
            raw = extract_hyperlink_path(row.get("download_path", ""))
            if not raw:
                continue
            folders.add(str(Path(raw).resolve().parent))
    return folders


def collect_extra_manifest_folders(baseline_folders: set[str]) -> list[dict]:
    rows: list[dict] = []
    for manifest_path in sorted(VBDEN_ROOT.rglob("_download_manifest.json"), key=lambda p: str(p).lower()):
        folder = manifest_path.parent.resolve()
        if str(folder) in baseline_folders:
            continue
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
        rows.append(
            {
                "reason": "post_bad_rerun_extra_folder",
                "folder": str(folder),
                "record_id": str(data.get("record_id", "") or "").strip(),
                "so_den": str(data.get("so_den", "") or "").strip(),
                "so_ky_hieu": str(data.get("so_ky_hieu", "") or "").strip(),
                "agency": str(data.get("agency", "") or "").strip(),
            }
        )
    return rows


def collect_manual_suspicious_folders() -> list[dict]:
    rows: list[dict] = []
    for folder in MANUAL_SUSPICIOUS_FOLDERS:
        if not folder.exists():
            continue
        manifest_path = folder / "_download_manifest.json"
        data = json.loads(manifest_path.read_text(encoding="utf-8")) if manifest_path.exists() else {}
        rows.append(
            {
                "reason": "manual_suspicious_folder",
                "folder": str(folder.resolve()),
                "record_id": str(data.get("record_id", "") or "").strip(),
                "so_den": str(data.get("so_den", "") or "").strip(),
                "so_ky_hieu": str(data.get("so_ky_hieu", "") or "").strip(),
                "agency": str(data.get("agency", "") or "").strip(),
            }
        )
    return rows


def dedupe_rows(rows: list[dict]) -> list[dict]:
    seen: set[str] = set()
    ordered: list[dict] = []
    for row in rows:
        folder = str(row.get("folder", "") or "").strip()
        if not folder or folder in seen:
            continue
        seen.add(folder)
        ordered.append(row)
    return ordered


def move_to_quarantine(rows: list[dict], stamp: str) -> tuple[list[dict], list[dict]]:
    moved: list[dict] = []
    failed: list[dict] = []
    run_root = QUARANTINE_ROOT / stamp
    run_root.mkdir(parents=True, exist_ok=True)

    for row in rows:
        folder = Path(str(row.get("folder", "") or ""))
        if not folder.exists():
            continue
        rel = folder.resolve().relative_to(VBDEN_ROOT.resolve())
        target = run_root / rel
        target.parent.mkdir(parents=True, exist_ok=True)
        try:
            if target.exists():
                shutil.rmtree(target)
            shutil.move(str(folder), str(target))
            moved.append({**row, "quarantine_path": str(target)})
        except Exception as exc:
            failed.append({**row, "error": str(exc)})
    return moved, failed


def mark_workbook_for_redownload(record_ids: set[str]) -> dict:
    if not record_ids:
        return {"updated_rows": 0, "matched_records": []}

    wb = load_workbook(WORKBOOK_PATH)
    updated_rows = 0
    matched_records: list[dict] = []

    for ws in wb.worksheets:
        header_map = {
            str(ws.cell(1, col).value or "").strip(): col for col in range(1, ws.max_column + 1)
        }
        rid_col = header_map.get("Record ID")
        delete_col = header_map.get("Xoá dữ liệu")
        if not rid_col or not delete_col:
            continue
        file_col = header_map.get("file download")
        path_col = header_map.get("download_path")
        status_col = header_map.get("status")
        for row_idx in range(2, ws.max_row + 1):
            record_id = str(ws.cell(row_idx, rid_col).value or "").strip()
            if record_id not in record_ids:
                continue
            ws.cell(row_idx, delete_col).value = "CO"
            if file_col:
                ws.cell(row_idx, file_col).value = ""
            if path_col:
                ws.cell(row_idx, path_col).value = ""
            if status_col:
                ws.cell(row_idx, status_col).value = "Pending rebuild"
            updated_rows += 1
            matched_records.append(
                {
                    "sheet": ws.title,
                    "row": row_idx,
                    "record_id": record_id,
                    "so_den": str(ws.cell(row_idx, 2).value or "").strip(),
                    "so_ky_hieu": str(ws.cell(row_idx, 4).value or "").strip(),
                }
            )

    wb.save(WORKBOOK_PATH)
    return {"updated_rows": updated_rows, "matched_records": matched_records}


def main() -> None:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    baseline_folders = load_baseline_folders()
    extra_rows = collect_extra_manifest_folders(baseline_folders)
    manual_rows = collect_manual_suspicious_folders()
    target_rows = dedupe_rows([*extra_rows, *manual_rows])

    moved_rows, failed_rows = move_to_quarantine(target_rows, stamp)
    record_ids_to_redownload = {
        str(row.get("record_id", "") or "").strip()
        for row in moved_rows
        if str(row.get("record_id", "") or "").strip()
    }
    workbook_result = mark_workbook_for_redownload(record_ids_to_redownload)

    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    report_path = REPORT_DIR / f"vbden_redownload_quarantine_{stamp}.json"
    payload = {
        "created_at": stamp,
        "vbden_root": str(VBDEN_ROOT.resolve()),
        "workbook_path": str(WORKBOOK_PATH.resolve()),
        "baseline_audit_csv": str(BASELINE_AUDIT_CSV.resolve()),
        "baseline_folder_count": len(baseline_folders),
        "extra_folder_count": len(extra_rows),
        "manual_folder_count": len(manual_rows),
        "target_folder_count": len(target_rows),
        "moved_folder_count": len(moved_rows),
        "failed_folder_count": len(failed_rows),
        "record_ids_marked_for_redownload": sorted(record_ids_to_redownload),
        "workbook_update": workbook_result,
        "moved_rows": moved_rows,
        "failed_rows": failed_rows,
    }
    report_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"report": str(report_path), "moved": len(moved_rows), "marked": len(record_ids_to_redownload)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
