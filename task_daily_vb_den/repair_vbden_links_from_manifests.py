from __future__ import annotations

import argparse
import csv
import json
import shutil
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook


MANIFEST_NAME = "_download_manifest.json"


def clean_text(value: object) -> str:
    return str(value or "").strip()


def norm(value: object) -> str:
    text = clean_text(value).lower()
    return "".join(ch for ch in text if ch.isalnum())


def formula_for_path(path: object) -> str:
    text = clean_text(path)
    if not text:
        return ""
    candidate = Path(text)
    if not candidate.exists():
        return ""
    return f'=HYPERLINK("{candidate}", "Mở File")'


def read_json(path: Path) -> dict:
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except Exception:
        return {}


@dataclass
class ManifestRow:
    record_id: str
    so_den: str
    so_ky_hieu: str
    agency: str
    formula: str


def load_manifests(vbden_root: Path) -> list[ManifestRow]:
    rows: list[ManifestRow] = []
    for manifest_path in sorted(vbden_root.rglob(MANIFEST_NAME), key=lambda item: str(item).casefold()):
        payload = read_json(manifest_path)
        formula = formula_for_path(payload.get("file_path", ""))
        if not formula:
            continue
        rows.append(
            ManifestRow(
                record_id=clean_text(payload.get("record_id", "")),
                so_den=clean_text(payload.get("so_den", "")),
                so_ky_hieu=clean_text(payload.get("so_ky_hieu", "")),
                agency=clean_text(payload.get("agency", "")),
                formula=formula,
            )
        )
    return rows


def build_index(rows: list[ManifestRow]) -> dict[str, dict]:
    def unique_formula_map(pairs: list[tuple[str, str]]) -> dict[str, str]:
        grouped: dict[str, set[str]] = defaultdict(set)
        for key, formula in pairs:
            if key:
                grouped[key].add(formula)
        return {key: next(iter(values)) for key, values in grouped.items() if len(values) == 1}

    full_pairs: list[tuple[str, str]] = []
    biz_pairs: list[tuple[str, str]] = []
    agency_pairs: list[tuple[str, str]] = []
    record_pairs: list[tuple[str, str]] = []

    for row in rows:
        full_pairs.append((f"{norm(row.so_den)}|{norm(row.so_ky_hieu)}|{norm(row.agency)}", row.formula))
        biz_pairs.append((f"{norm(row.so_den)}|{norm(row.so_ky_hieu)}", row.formula))
        agency_pairs.append((f"{norm(row.so_ky_hieu)}|{norm(row.agency)}", row.formula))
        record_pairs.append((norm(row.record_id), row.formula))

    return {
        "by_full": unique_formula_map(full_pairs),
        "by_biz": unique_formula_map(biz_pairs),
        "by_symbol_agency": unique_formula_map(agency_pairs),
        "by_record_id": unique_formula_map(record_pairs),
    }


def desired_formula(index: dict[str, dict], *, record_id: str, so_den: str, so_ky_hieu: str, agency: str) -> str:
    keys = [
        ("by_full", f"{norm(so_den)}|{norm(so_ky_hieu)}|{norm(agency)}"),
        ("by_biz", f"{norm(so_den)}|{norm(so_ky_hieu)}"),
        ("by_symbol_agency", f"{norm(so_ky_hieu)}|{norm(agency)}"),
    ]
    for group, key in keys:
        value = index[group].get(key, "")
        if value:
            return value
    return ""


def backup_file(path: Path, suffix: str) -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = path.with_name(path.name + f".{suffix}_{stamp}.bak")
    shutil.copy2(path, backup)
    return backup


def repair_audit(audit_path: Path, index: dict[str, dict], apply: bool) -> dict:
    with audit_path.open("r", encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.reader(handle))
    if not rows:
        return {"updated": 0, "cleared": 0}

    header = rows[0]
    body = rows[1:]
    updated = 0
    cleared = 0

    for row in body:
        if len(row) < 13:
            continue
        target = desired_formula(
            index,
            record_id=row[0],
            so_den=row[1],
            so_ky_hieu=row[2],
            agency=row[3],
        )
        current = clean_text(row[12])
        if current == target:
            continue
        if target:
            updated += 1
        elif current:
            cleared += 1
        row[12] = target

    if apply:
        backup_file(audit_path, "link_repair")
        with audit_path.open("w", encoding="utf-8-sig", newline="") as handle:
            writer = csv.writer(handle)
            writer.writerow(header)
            writer.writerows(body)
    return {"updated": updated, "cleared": cleared}


def repair_workbook(
    workbook_path: Path,
    index: dict[str, dict],
    apply: bool,
    *,
    include_processed: bool = False,
) -> dict:
    wb = load_workbook(workbook_path)
    summary: dict[str, dict[str, int]] = {}
    target_sheets = ["Daily_Tasks"]
    if include_processed:
        target_sheets.append("VB_da_xu_ly")

    for sheet_name in target_sheets:
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        headers = {clean_text(ws.cell(1, col).value): col for col in range(1, ws.max_column + 1)}
        record_col = headers.get("Record ID")
        so_den_col = headers.get("Số đến")
        symbol_col = headers.get("ký hiệu")
        agency_col = headers.get("cơ quan ban hành")
        download_col = headers.get("download_path")
        file_download_col = headers.get("file download")
        if not all((record_col, so_den_col, symbol_col, agency_col, download_col, file_download_col)):
            continue

        updated = 0
        cleared = 0
        for row_idx in range(2, ws.max_row + 1):
            record_id = clean_text(ws.cell(row_idx, record_col).value)
            so_den = clean_text(ws.cell(row_idx, so_den_col).value)
            so_ky_hieu = clean_text(ws.cell(row_idx, symbol_col).value)
            agency = clean_text(ws.cell(row_idx, agency_col).value)
            if not any((record_id, so_den, so_ky_hieu, agency)):
                continue
            target = desired_formula(
                index,
                record_id=record_id,
                so_den=so_den,
                so_ky_hieu=so_ky_hieu,
                agency=agency,
            )
            current = clean_text(ws.cell(row_idx, download_col).value)
            if current == target:
                continue
            if target:
                updated += 1
            elif current:
                cleared += 1
            ws.cell(row_idx, download_col).value = target
            ws.cell(row_idx, file_download_col).value = target
        summary[sheet_name] = {"updated": updated, "cleared": cleared}

    if apply:
        backup_file(workbook_path, "link_repair")
        wb.save(workbook_path)
    wb.close()
    return summary


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--vbden-root", required=True)
    parser.add_argument("--audit", required=True)
    parser.add_argument("--workbook", required=True)
    parser.add_argument("--apply", action="store_true")
    parser.add_argument("--include-processed", action="store_true")
    args = parser.parse_args()

    vbden_root = Path(args.vbden_root).resolve()
    audit_path = Path(args.audit).resolve()
    workbook_path = Path(args.workbook).resolve()
    report_path = audit_path.parent / f"repair_vbden_links_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"

    manifests = load_manifests(vbden_root)
    index = build_index(manifests)
    audit_summary = repair_audit(audit_path, index, args.apply)
    workbook_summary = repair_workbook(
        workbook_path,
        index,
        args.apply,
        include_processed=bool(args.include_processed),
    )
    report = {
        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "apply": bool(args.apply),
        "vbden_root": str(vbden_root),
        "audit": str(audit_path),
        "workbook": str(workbook_path),
        "manifest_rows": len(manifests),
        "audit_summary": audit_summary,
        "workbook_summary": workbook_summary,
    }
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"report_path": str(report_path), **report}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
