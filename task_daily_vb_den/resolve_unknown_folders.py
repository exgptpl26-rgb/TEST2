from __future__ import annotations

import argparse
import csv
import json
import shutil
from collections import Counter
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from agency_normalization import plain_ascii_text


MANIFEST_NAME = "_download_manifest.json"
WORKBOOK_PATH = Path(
    r".\processed\VBSTC_PORTAL\NEW_PORTAL\DS ho so can xu ly\14.05.26.vb den cho xu ly NEW PORTAL_mode1.xlsx"
)


FALLBACK_RECORD_METADATA = {
    "26.5.12.501.VBDEN": {
        "agency_original": "Thái Văn Khánh Hòa",
        "agency_source": "behavior_events_saved_path",
    },
    "26.5.12.214.VBDEN": {
        "agency_original": "Ngô Văn Dương",
        "agency_source": "behavior_events_saved_path",
    },
}


def read_json(path: Path) -> dict:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}


def write_json(path: Path, payload: dict) -> None:
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    stem = path.stem
    suffix = path.suffix
    parent = path.parent
    index = 2
    while True:
        candidate = parent / f"{stem}__dup{index}{suffix}"
        if not candidate.exists():
            return candidate
        index += 1


def prune_empty_dirs(start: Path, stop: Path) -> None:
    current = start
    stop = stop.resolve()
    while True:
        try:
            current_resolved = current.resolve()
        except Exception:
            current_resolved = Path(str(current))
        if current_resolved == stop:
            break
        if not current.exists() or not current.is_dir():
            break
        try:
            has_items = any(current.iterdir())
        except Exception:
            break
        if has_items:
            break
        try:
            current.rmdir()
        except OSError:
            break
        parent = current.parent
        if parent == current:
            break
        current = parent


def normalize_folder_name(raw: str) -> str:
    text = plain_ascii_text(raw or "")
    text = " ".join(text.split()).strip()
    return text or "UNKNOWN"


def load_record_metadata(workbook_path: Path) -> dict[str, dict]:
    metadata: dict[str, dict] = {}
    if not workbook_path.exists():
        return metadata
    wb = load_workbook(workbook_path, read_only=True, data_only=True)
    for ws in wb.worksheets:
        rows = ws.iter_rows(values_only=True)
        header = next(rows, None)
        if not header:
            continue
        try:
            record_idx = header.index("Record ID")
            so_den_idx = header.index("Số đến")
            symbol_idx = header.index("ký hiệu")
            title_idx = header.index("trích yếu")
            agency_idx = header.index("cơ quan ban hành")
        except ValueError:
            continue
        for row in rows:
            record_id = str(row[record_idx] or "").strip()
            if not record_id:
                continue
            agency_original = str(row[agency_idx] or "").strip()
            if not agency_original:
                continue
            metadata[record_id] = {
                "record_id": record_id,
                "so_den": str(row[so_den_idx] or "").strip(),
                "symbol": str(row[symbol_idx] or "").strip(),
                "title_original": str(row[title_idx] or "").strip(),
                "agency_original": agency_original,
                "agency_ascii": normalize_folder_name(agency_original),
                "agency_source": f"excel:{ws.title}",
            }
    return metadata


def build_resolution_map(workbook_path: Path) -> dict[str, dict]:
    resolved = load_record_metadata(workbook_path)
    for record_id, payload in FALLBACK_RECORD_METADATA.items():
        if record_id in resolved:
            continue
        agency_original = payload["agency_original"]
        resolved[record_id] = {
            "record_id": record_id,
            "so_den": "",
            "symbol": "",
            "title_original": "",
            "agency_original": agency_original,
            "agency_ascii": normalize_folder_name(agency_original),
            "agency_source": payload["agency_source"],
        }
    return resolved


def update_manifest_paths(manifest: dict, destination_folder: Path) -> dict:
    updated = dict(manifest)
    saved_filename = str(updated.get("saved_filename", "") or "").strip()
    if saved_filename:
        updated["file_path"] = str(destination_folder / saved_filename)
    bundle_saved_filename = str(updated.get("bundle_saved_filename", "") or "").strip()
    if bundle_saved_filename:
        updated["bundle_file_path"] = str(destination_folder / bundle_saved_filename)
    return updated


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--root", default=r".\processed\VBSTC_PORTAL\NEW_PORTAL\VBDEN_26")
    parser.add_argument("--apply", action="store_true")
    args = parser.parse_args()

    root = Path(args.root).resolve()
    unknown_root = root / "UNKNOWN"
    processed_root = root.parents[2]
    logs_dir = processed_root / "logs"
    logs_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    csv_path = logs_dir / f"resolve_unknown_folders_{stamp}.csv"
    json_path = logs_dir / f"resolve_unknown_folders_{stamp}.json"

    resolution_map = build_resolution_map(WORKBOOK_PATH.resolve())
    summary = Counter()
    rows: list[dict] = []

    if not unknown_root.exists():
        payload = {
            "root": str(root),
            "unknown_root": str(unknown_root),
            "apply": bool(args.apply),
            "summary": {"unknown_root_missing": 1},
            "rows": [],
        }
        write_json(json_path, payload)
        with csv_path.open("w", newline="", encoding="utf-8-sig") as handle:
            writer = csv.DictWriter(
                handle,
                fieldnames=[
                    "status",
                    "record_id",
                    "so_den",
                    "so_ky_hieu",
                    "source_folder",
                    "target_folder",
                    "agency_ascii",
                    "agency_original",
                    "agency_source",
                ],
            )
            writer.writeheader()
        print(json.dumps({"summary": payload["summary"], "csv": str(csv_path), "json": str(json_path)}, ensure_ascii=False, indent=2))
        return 0

    for manifest_path in sorted(unknown_root.rglob(MANIFEST_NAME), key=lambda p: str(p).lower()):
        folder = manifest_path.parent
        manifest = read_json(manifest_path)
        record_id = str(manifest.get("record_id", "") or "").strip()
        resolved = resolution_map.get(record_id)
        row = {
            "status": "",
            "record_id": record_id,
            "so_den": str(manifest.get("so_den", "") or "").strip(),
            "so_ky_hieu": str(manifest.get("so_ky_hieu", "") or "").strip(),
            "source_folder": str(folder),
            "target_folder": "",
            "agency_ascii": "",
            "agency_original": "",
            "agency_source": "",
        }
        if not resolved:
            row["status"] = "unresolved_no_metadata"
            summary[row["status"]] += 1
            rows.append(row)
            continue

        target_top = root / resolved["agency_ascii"]
        target_top.mkdir(parents=True, exist_ok=True)
        destination = unique_path(target_top / folder.name)
        row["target_folder"] = str(destination)
        row["agency_ascii"] = resolved["agency_ascii"]
        row["agency_original"] = resolved["agency_original"]
        row["agency_source"] = resolved["agency_source"]

        if args.apply:
            updated_manifest = update_manifest_paths(manifest, destination)
            updated_manifest["agency"] = resolved["agency_ascii"]
            updated_manifest["agency_original"] = resolved["agency_original"]
            updated_manifest["agency_resolution_source"] = resolved["agency_source"]
            if resolved.get("title_original"):
                updated_manifest["trich_yeu_original"] = resolved["title_original"]
            write_json(manifest_path, updated_manifest)
            shutil.move(str(folder), str(destination))
            prune_empty_dirs(folder.parent, root)
            moved_manifest_path = destination / MANIFEST_NAME
            moved_manifest = read_json(moved_manifest_path)
            moved_manifest = update_manifest_paths(moved_manifest, destination)
            moved_manifest["agency"] = resolved["agency_ascii"]
            moved_manifest["agency_original"] = resolved["agency_original"]
            moved_manifest["agency_resolution_source"] = resolved["agency_source"]
            moved_manifest["resolved_from_unknown_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            if resolved.get("title_original"):
                moved_manifest["trich_yeu_original"] = resolved["title_original"]
            write_json(moved_manifest_path, moved_manifest)
            row["status"] = "resolved_and_moved"
        else:
            row["status"] = "resolution_available"

        summary[row["status"]] += 1
        rows.append(row)

    fieldnames = [
        "status",
        "record_id",
        "so_den",
        "so_ky_hieu",
        "source_folder",
        "target_folder",
        "agency_ascii",
        "agency_original",
        "agency_source",
    ]
    with csv_path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

    payload = {
        "root": str(root),
        "unknown_root": str(unknown_root),
        "apply": bool(args.apply),
        "summary": dict(summary),
        "rows": rows,
    }
    write_json(json_path, payload)
    print(
        json.dumps(
            {
                "summary": dict(summary),
                "csv": str(csv_path),
                "json": str(json_path),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
