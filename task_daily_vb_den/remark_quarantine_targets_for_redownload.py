from __future__ import annotations

import json
import unicodedata
from collections import defaultdict
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parent
REPORT_PATH = ROOT / "processed" / "logs" / "vbden_redownload_quarantine_20260520_080408.json"
WORKBOOK_PATH = (
    ROOT
    / "processed"
    / "VBSTC_PORTAL"
    / "NEW_PORTAL"
    / "DS ho so can xu ly"
    / "14.05.26.vb den cho xu ly NEW PORTAL_mode1.xlsx"
)


def _norm(text: object) -> str:
    value = str(text or "").strip().lower()
    value = unicodedata.normalize("NFKD", value)
    value = "".join(ch for ch in value if not unicodedata.combining(ch))
    for ch in '/\\:*?"<>|()[],.;':
        value = value.replace(ch, " ")
    return " ".join(value.split())


def main() -> None:
    report = json.loads(REPORT_PATH.read_text(encoding="utf-8"))
    target_symbols = {
        _norm(item.get("so_ky_hieu"))
        for item in report.get("moved_rows", [])
        if str(item.get("so_ky_hieu") or "").strip()
    }
    if not target_symbols:
        raise RuntimeError("No target symbols found in quarantine report")

    wb = load_workbook(WORKBOOK_PATH)
    ws = wb["Daily_Tasks"]

    idx_symbol = 4
    idx_delete = 15
    idx_record = 16
    idx_file_download = 10
    idx_download_path = 19

    symbol_rows: dict[str, list[int]] = defaultdict(list)
    for row_idx in range(2, ws.max_row + 1):
        symbol_rows[_norm(ws.cell(row_idx, idx_symbol).value)].append(row_idx)

    ambiguous = {
        symbol: rows
        for symbol, rows in symbol_rows.items()
        if symbol in target_symbols and len(rows) > 1
    }
    if ambiguous:
        raise RuntimeError(f"Ambiguous symbols in workbook: {ambiguous}")

    updated = []
    missing = []
    for symbol in sorted(target_symbols):
        rows = symbol_rows.get(symbol, [])
        if not rows:
            missing.append(symbol)
            continue
        row_idx = rows[0]
        ws.cell(row_idx, idx_delete).value = "XOA"
        ws.cell(row_idx, idx_file_download).value = None
        ws.cell(row_idx, idx_download_path).value = None
        updated.append(
            {
                "row": row_idx,
                "record_id": ws.cell(row_idx, idx_record).value,
                "symbol": ws.cell(row_idx, idx_symbol).value,
            }
        )

    wb.save(WORKBOOK_PATH)

    print(
        json.dumps(
            {
                "workbook": str(WORKBOOK_PATH),
                "target_symbols": len(target_symbols),
                "updated_rows": len(updated),
                "missing_symbols": missing,
                "sample_updated": updated[:20],
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
