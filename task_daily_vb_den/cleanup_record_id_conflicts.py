from __future__ import annotations

import argparse
import csv
import json
import re
import shutil
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from vbden_postrun_audit import FolderEntry, scan_folder_entries


RECORD_ID_TAIL_RE = re.compile(r"^(?:\d+\.){3}(?P<tail>\d+)\.VBDEN$", re.IGNORECASE)


def normalize_number(value: object) -> str:
    text = str(value or "").strip()
    if not text:
        return ""
    digits = re.sub(r"[^\d]", "", text)
    if not digits:
        return ""
    normalized = digits.lstrip("0")
    return normalized or "0"


def record_id_tail(record_id: object) -> str:
    match = RECORD_ID_TAIL_RE.match(str(record_id or "").strip())
    if not match:
        return ""
    return normalize_number(match.group("tail"))


def file_rows(entry: FolderEntry) -> list[dict]:
    return [
        {
            "name": file_entry.file_name,
            "sha256": file_entry.file_sha256,
            "size": file_entry.size,
        }
        for file_entry in entry.files
    ]


def build_conflict_groups(entries: list[FolderEntry]) -> tuple[list[dict], list[dict]]:
    by_record_id: dict[str, list[FolderEntry]] = defaultdict(list)
    for entry in entries:
        record_id = str(entry.record_id or "").strip()
        if record_id:
            by_record_id[record_id].append(entry)

    safe_groups: list[dict] = []
    ambiguous_groups: list[dict] = []
    for record_id, group_entries in sorted(by_record_id.items()):
        unique_entries = list({str(item.folder): item for item in group_entries}.values())
        if len(unique_entries) < 2:
            continue
        tail = record_id_tail(record_id)
        hits = [item for item in unique_entries if normalize_number(item.so_den) == tail]
        payload = {
            "record_id": record_id,
            "tail": tail,
            "items": [
                {
                    "top_level": item.top_level,
                    "agency": item.agency_raw,
                    "symbol": item.symbol,
                    "so_den": item.so_den,
                    "folder": str(item.folder),
                    "manifest_path": str(item.manifest_path),
                    "files": file_rows(item),
                }
                for item in unique_entries
            ],
        }
        if len(hits) == 1:
            keeper = hits[0]
            losers = [item for item in unique_entries if str(item.folder) != str(keeper.folder)]
            safe_groups.append(
                {
                    **payload,
                    "keeper_folder": str(keeper.folder),
                    "keeper_symbol": keeper.symbol,
                    "keeper_so_den": keeper.so_den,
                    "archive_folders": [str(item.folder) for item in losers],
                }
            )
        else:
            ambiguous_groups.append({**payload, "hit_count": len(hits)})
    return safe_groups, ambiguous_groups


def ensure_under_root(root: Path, path: Path) -> None:
    try:
        path.resolve().relative_to(root.resolve())
    except Exception as exc:
        raise RuntimeError(f"path escapes root: {path}") from exc


def unique_dest(path: Path) -> Path:
    if not path.exists():
        return path
    stem = path.name
    for index in range(1, 10000):
        candidate = path.with_name(f"{stem}__dup{index:03d}")
        if not candidate.exists():
            return candidate
    raise RuntimeError(f"unable to allocate unique archive path for {path}")


def prune_empty_parents(folder: Path, stop_root: Path) -> list[str]:
    removed: list[str] = []
    current = folder
    while True:
        if current == stop_root:
            break
        try:
            next(current.iterdir())
            break
        except StopIteration:
            current.rmdir()
            removed.append(str(current))
            current = current.parent
        except Exception:
            break
    return removed


def apply_cleanup(root: Path, safe_groups: list[dict], backup_root: Path) -> tuple[list[dict], list[str]]:
    archived_rows: list[dict] = []
    removed_empty_dirs: list[str] = []
    for group in safe_groups:
        keeper_folder = Path(group["keeper_folder"])
        ensure_under_root(root, keeper_folder)
        for folder_text in group["archive_folders"]:
            source = Path(folder_text)
            ensure_under_root(root, source)
            if not source.exists():
                archived_rows.append(
                    {
                        "record_id": group["record_id"],
                        "action": "missing_source",
                        "keeper_folder": str(keeper_folder),
                        "archived_from": str(source),
                        "archived_to": "",
                    }
                )
                continue
            relative = source.resolve().relative_to(root.resolve())
            destination = unique_dest(backup_root / relative)
            destination.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(source), str(destination))
            archived_rows.append(
                {
                    "record_id": group["record_id"],
                    "action": "archived",
                    "keeper_folder": str(keeper_folder),
                    "archived_from": str(source),
                    "archived_to": str(destination),
                }
            )
            removed_empty_dirs.extend(prune_empty_parents(source.parent, root))
    return archived_rows, removed_empty_dirs


def write_latest_copy(source: Path, latest_path: Path) -> None:
    latest_path.write_bytes(source.read_bytes())


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--root",
        default=r".\processed\VBSTC_PORTAL\NEW_PORTAL\VBDEN_26",
        help="Root VBDEN tree to clean",
    )
    parser.add_argument(
        "--apply",
        action="store_true",
        help="Deprecated: record_id is not a portal identity key, so this flag is ignored",
    )
    args = parser.parse_args()

    root = Path(args.root).resolve()
    processed_root = root.parents[2]
    logs_dir = processed_root / "logs"
    logs_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    entries = scan_folder_entries(root)
    safe_groups, ambiguous_groups = build_conflict_groups(entries)

    archived_rows: list[dict] = []
    removed_empty_dirs: list[str] = []
    apply_ignored = bool(args.apply)

    report_csv = logs_dir / f"record_id_conflict_cleanup_{stamp}.csv"
    report_json = logs_dir / f"record_id_conflict_cleanup_{stamp}.json"
    queue_json = logs_dir / f"record_id_conflict_queue_{stamp}.json"
    queue_csv = logs_dir / f"record_id_conflict_queue_{stamp}.csv"

    csv_rows: list[dict] = []
    for group in safe_groups:
        for item in group["items"]:
            csv_rows.append(
                {
                    "status": "safe_conflict",
                    "record_id": group["record_id"],
                    "tail": group["tail"],
                    "keeper_folder": group["keeper_folder"],
                    "folder": item["folder"],
                    "symbol": item["symbol"],
                    "so_den": item["so_den"],
                    "action": "informational_only",
                }
            )
    for group in ambiguous_groups:
        for item in group["items"]:
            csv_rows.append(
                {
                    "status": "ambiguous_conflict",
                    "record_id": group["record_id"],
                    "tail": group["tail"],
                    "keeper_folder": "",
                    "folder": item["folder"],
                    "symbol": item["symbol"],
                    "so_den": item["so_den"],
                    "action": "informational_only",
                }
            )
    for row in archived_rows:
        csv_rows.append(
            {
                "status": row["action"],
                "record_id": row["record_id"],
                "tail": "",
                "keeper_folder": row["keeper_folder"],
                "folder": row["archived_from"],
                "symbol": "",
                "so_den": "",
                "action": row["archived_to"],
            }
        )

    fieldnames = ["status", "record_id", "tail", "keeper_folder", "folder", "symbol", "so_den", "action"]
    with report_csv.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(csv_rows)

    queue_rows = []
    for group in ambiguous_groups:
        for item in group["items"]:
            queue_rows.append(
                {
                    "record_id": group["record_id"],
                    "tail": group["tail"],
                    "hit_count": group["hit_count"],
                    "folder": item["folder"],
                    "symbol": item["symbol"],
                    "so_den": item["so_den"],
                }
            )
    with queue_csv.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=["record_id", "tail", "hit_count", "folder", "symbol", "so_den"])
        writer.writeheader()
        writer.writerows(queue_rows)
    queue_json.write_text(json.dumps({"rows": ambiguous_groups}, ensure_ascii=False, indent=2), encoding="utf-8")

    latest_report_csv = logs_dir / "record_id_conflict_cleanup_latest.csv"
    latest_report_json = logs_dir / "record_id_conflict_cleanup_latest.json"
    latest_queue_csv = logs_dir / "record_id_conflict_queue_latest.csv"
    latest_queue_json = logs_dir / "record_id_conflict_queue_latest.json"
    write_latest_copy(report_csv, latest_report_csv)
    write_latest_copy(queue_csv, latest_queue_csv)

    payload = {
        "root": str(root),
        "apply": bool(args.apply),
        "apply_ignored": apply_ignored,
        "record_id_is_not_portal_identity": True,
        "safe_conflict_count": len(safe_groups),
        "ambiguous_conflict_count": len(ambiguous_groups),
        "archived_folder_count": sum(1 for row in archived_rows if row["action"] == "archived"),
        "missing_source_count": sum(1 for row in archived_rows if row["action"] == "missing_source"),
        "removed_empty_dir_count": len(removed_empty_dirs),
        "backup_root": "",
        "report_csv": str(report_csv),
        "queue_csv": str(queue_csv),
        "queue_json": str(queue_json),
        "latest_report_csv": str(latest_report_csv),
        "latest_report_json": str(latest_report_json),
        "latest_queue_csv": str(latest_queue_csv),
        "latest_queue_json": str(latest_queue_json),
        "safe_groups": safe_groups,
        "ambiguous_groups": ambiguous_groups,
        "archived_rows": archived_rows,
        "removed_empty_dirs": removed_empty_dirs,
    }
    report_json.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    write_latest_copy(report_json, latest_report_json)
    write_latest_copy(queue_json, latest_queue_json)
    print(
        json.dumps(
            {
                "root": str(root),
                "apply": bool(args.apply),
                "safe_conflict_count": len(safe_groups),
                "ambiguous_conflict_count": len(ambiguous_groups),
                "archived_folder_count": sum(1 for row in archived_rows if row["action"] == "archived"),
                "missing_source_count": sum(1 for row in archived_rows if row["action"] == "missing_source"),
                "removed_empty_dir_count": len(removed_empty_dirs),
                "apply_ignored": apply_ignored,
                "backup_root": "",
                "report_csv": str(report_csv),
                "queue_csv": str(queue_csv),
                "queue_json": str(queue_json),
                "json": str(report_json),
                "latest_report_csv": str(latest_report_csv),
                "latest_report_json": str(latest_report_json),
                "latest_queue_csv": str(latest_queue_csv),
                "latest_queue_json": str(latest_queue_json),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
