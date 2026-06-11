from __future__ import annotations

import argparse
import csv
import hashlib
import json
import re
import shutil
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from agency_normalization import canonical_agency_from_symbol as shared_canonical_agency_from_symbol
from agency_normalization import canonical_agency_name as shared_canonical_agency_name


MANIFEST_NAME = "_download_manifest.json"


def canonical_agency_name(raw: object) -> str:
    return shared_canonical_agency_name(raw)


def canonical_agency_from_symbol(raw: object) -> str:
    return shared_canonical_agency_from_symbol(raw)


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def read_json(path: Path) -> dict:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}


def write_json(path: Path, payload: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    stem = path.stem
    suffix = path.suffix
    parent = path.parent
    idx = 2
    while True:
        candidate = parent / f"{stem}__dup{idx}{suffix}"
        if not candidate.exists():
            return candidate
        idx += 1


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
        current.rmdir()
        parent = current.parent
        if parent == current:
            break
        current = parent


def parse_record_date(record_id: str) -> tuple[int, int, int]:
    match = re.match(r"^(\d{2})\.(\d{1,2})\.(\d{2})\.", str(record_id or "").strip())
    if not match:
        return (0, 0, 0)
    yy, mm, dd = match.groups()
    return (2000 + int(yy), int(mm), int(dd))


def parse_folder_suffix(folder_name: str) -> tuple[int, int, int]:
    match = re.search(r"_(\d+)_(\d{2})\.(\d{2})$", folder_name)
    if not match:
        return (0, 0, 0)
    so_den, dd, mm = match.groups()
    return (int(mm), int(dd), int(so_den))


def top_level_dir_name(path: Path, root: Path) -> str:
    try:
        rel = path.resolve().relative_to(root.resolve())
    except Exception:
        rel = path
    parts = rel.parts
    return parts[0] if parts else ""


@dataclass
class FolderEntry:
    folder: Path
    manifest_path: Path
    manifest: dict
    agency: str
    symbol: str
    record_id: str
    so_den: str
    files: list[Path]
    file_signature: tuple[tuple[str, int, str], ...]


def scan_folder_entries(root: Path) -> list[FolderEntry]:
    entries: list[FolderEntry] = []
    for manifest_path in sorted(root.rglob(MANIFEST_NAME), key=lambda p: str(p).lower()):
        folder = manifest_path.parent
        try:
            files = sorted(
                [item for item in folder.iterdir() if item.is_file() and item.name != MANIFEST_NAME],
                key=lambda p: p.name.lower(),
            )
        except Exception:
            continue
        if not files:
            continue
        manifest = read_json(manifest_path)
        agency = canonical_agency_name(manifest.get("agency", "")) or top_level_dir_name(folder, root) or "UNKNOWN"
        symbol = str(manifest.get("so_ky_hieu", "") or "").strip()
        record_id = str(manifest.get("record_id", "") or "").strip()
        so_den = str(manifest.get("so_den", "") or "").strip()
        file_signature = []
        for file_path in files:
            try:
                digest = sha256(file_path)
            except Exception:
                digest = ""
            try:
                size = file_path.stat().st_size
            except Exception:
                size = 0
            file_signature.append((digest, size, file_path.suffix.lower()))
        entries.append(
            FolderEntry(
                folder=folder,
                manifest_path=manifest_path,
                manifest=manifest,
                agency=agency,
                symbol=symbol,
                record_id=record_id,
                so_den=so_den,
                files=files,
                file_signature=tuple(sorted(file_signature)),
            )
        )
    return entries


def keeper_sort_key(entry: FolderEntry) -> tuple[int, int, int, int, int, int, int]:
    record_date = parse_record_date(entry.record_id)
    folder_mm, folder_dd, folder_so_den = parse_folder_suffix(entry.folder.name)
    so_den_int = int(re.search(r"\d+", entry.so_den).group(0)) if re.search(r"\d+", entry.so_den) else 0
    file_count = len(entry.files)
    path_penalty = -len(str(entry.folder))
    preferred_agency = canonical_agency_from_symbol(entry.symbol)
    preferred_agency_hit = 1 if preferred_agency and entry.agency == preferred_agency else 0
    return (
        preferred_agency_hit,
        record_date[0],
        record_date[1],
        record_date[2],
        folder_mm * 1000 + folder_dd,
        max(so_den_int, folder_so_den),
        file_count * 10000 + path_penalty,
    )


def build_groups(entries: list[FolderEntry]) -> dict[tuple[str, str, tuple[tuple[str, int, str], ...]], list[FolderEntry]]:
    groups: dict[tuple[str, str, tuple[tuple[str, int, str], ...]], list[FolderEntry]] = defaultdict(list)
    for entry in entries:
        if not entry.symbol or not entry.so_den:
            continue
        key = (entry.symbol, entry.so_den, entry.file_signature)
        groups[key].append(entry)
    return groups


def choose_keeper(entries: list[FolderEntry]) -> FolderEntry:
    return sorted(entries, key=keeper_sort_key, reverse=True)[0]


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--root", required=True)
    parser.add_argument("--apply", action="store_true")
    parser.add_argument("--backup-root", default="")
    args = parser.parse_args()

    root = Path(args.root).resolve()
    entries = scan_folder_entries(root)
    groups = build_groups(entries)

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    processed_root = root.parents[2]
    logs_dir = processed_root / "logs"
    logs_dir.mkdir(parents=True, exist_ok=True)
    backup_root = (
        Path(args.backup_root).resolve()
        if args.backup_root
        else (root.parents[3] / "backup" / "strict_duplicate_record_folders" / stamp).resolve()
    )

    report_rows: list[dict] = []
    summary = Counter()
    duplicate_group_count = 0
    duplicate_folder_count = 0

    for key, group_entries in sorted(
        groups.items(),
        key=lambda item: (item[0][0], item[0][1], item[0][2], len(item[1])),
        reverse=False,
    ):
        if len(group_entries) < 2:
            continue
        duplicate_group_count += 1
        keeper = choose_keeper(group_entries)
        for entry in sorted(group_entries, key=lambda item: str(item.folder).lower()):
            row = {
                "agency": entry.agency,
                "so_ky_hieu": entry.symbol,
                "record_id": entry.record_id,
                "so_den": entry.so_den,
                "folder": str(entry.folder),
                "manifest_path": str(entry.manifest_path),
                "file_count": len(entry.files),
                "files": json.dumps([path.name for path in entry.files], ensure_ascii=False),
                "keeper_folder": str(keeper.folder),
                "keeper_agency": keeper.agency,
                "keeper_record_id": keeper.record_id,
                "keeper_so_den": keeper.so_den,
                "status": "",
                "backup_folder": "",
            }
            if entry.folder.resolve() == keeper.folder.resolve():
                row["status"] = "exact_duplicate_group_keeper"
                summary[row["status"]] += 1
                report_rows.append(row)
                continue

            duplicate_folder_count += 1
            row["status"] = "exact_duplicate_folder_archive_needed"
            if args.apply:
                rel = entry.folder.relative_to(root)
                destination = unique_path(backup_root / rel)
                destination.parent.mkdir(parents=True, exist_ok=True)
                shutil.move(str(entry.folder), str(destination))
                prune_empty_dirs(entry.folder.parent, root)
                row["status"] = "exact_duplicate_folder_archived"
                row["backup_folder"] = str(destination)
            summary[row["status"]] += 1
            report_rows.append(row)

    csv_path = logs_dir / f"strict_duplicate_folder_cleanup_{stamp}.csv"
    json_path = logs_dir / f"strict_duplicate_folder_cleanup_{stamp}.json"
    fieldnames = [
        "status",
        "agency",
        "so_ky_hieu",
        "record_id",
        "so_den",
        "folder",
        "manifest_path",
        "file_count",
        "files",
        "keeper_folder",
        "keeper_agency",
        "keeper_record_id",
        "keeper_so_den",
        "backup_folder",
    ]
    with csv_path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(report_rows)

    payload = {
        "root": str(root),
        "apply": bool(args.apply),
        "backup_root": str(backup_root),
        "summary": dict(summary),
        "duplicate_group_count": duplicate_group_count,
        "duplicate_folder_count": duplicate_folder_count,
        "report_csv": str(csv_path),
        "rows": report_rows,
    }
    write_json(json_path, payload)
    print(
        json.dumps(
            {
                "summary": dict(summary),
                "duplicate_group_count": duplicate_group_count,
                "duplicate_folder_count": duplicate_folder_count,
                "csv": str(csv_path),
                "json": str(json_path),
                "backup_root": str(backup_root),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
