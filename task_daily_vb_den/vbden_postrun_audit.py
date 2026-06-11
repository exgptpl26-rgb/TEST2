from __future__ import annotations

import argparse
import csv
import hashlib
import json
import re
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from agency_normalization import canonical_agency_name as shared_canonical_agency_name
from agency_normalization import detect_known_agency as shared_detect_known_agency
from agency_normalization import looks_like_private_party_name as shared_looks_like_private_party_name
from agency_normalization import plain_ascii_text as shared_plain_ascii_text
from agency_normalization import preferred_agency_folder_name as shared_preferred_agency_folder_name


MANIFEST_NAME = "_download_manifest.json"


def canonical_agency_name(raw: object) -> str:
    return shared_canonical_agency_name(raw)


def normalized_folder_label(raw: object) -> str:
    return re.sub(r"\s+", " ", shared_plain_ascii_text(raw)).strip().casefold()


def preferred_folder_name(raw: object, symbol: object = "") -> str:
    return shared_preferred_agency_folder_name(raw, symbol) or canonical_agency_name(raw) or str(raw or "").strip()


def folder_group(name: object) -> str:
    text = str(name or "").strip()
    if not text:
        return "other"
    if shared_detect_known_agency(text):
        return "agency"
    if shared_looks_like_private_party_name(text):
        return "private_party"
    return "other"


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


@dataclass
class FileEntry:
    file_path: Path
    file_name: str
    file_sha256: str
    size: int
    suffix: str


@dataclass
class FolderEntry:
    folder: Path
    manifest_path: Path
    manifest: dict
    top_level: str
    agency_raw: str
    agency_canonical: str
    symbol: str
    record_id: str
    so_den: str
    files: list[FileEntry]
    file_signature: tuple[tuple[str, int, str], ...]
    is_unknown: bool
    is_quarantine: bool


def scan_folder_entries(root: Path) -> list[FolderEntry]:
    entries: list[FolderEntry] = []
    for manifest_path in sorted(root.rglob(MANIFEST_NAME), key=lambda p: str(p).lower()):
        folder = manifest_path.parent
        try:
            rel_parts = folder.relative_to(root).parts
        except Exception:
            rel_parts = folder.parts
        top_level = rel_parts[0] if rel_parts else ""
        manifest = read_json(manifest_path)
        agency_raw = str(manifest.get("agency", "") or "").strip()
        agency_canonical = canonical_agency_name(agency_raw) or top_level or "UNKNOWN"
        symbol = str(manifest.get("so_ky_hieu", "") or "").strip()
        record_id = str(manifest.get("record_id", "") or "").strip()
        so_den = str(manifest.get("so_den", "") or "").strip()
        files: list[FileEntry] = []
        try:
            folder_items = sorted(folder.iterdir(), key=lambda p: p.name.lower())
        except Exception:
            folder_items = []
        for item in folder_items:
            if not item.is_file() or item.name == MANIFEST_NAME:
                continue
            try:
                digest = sha256(item)
            except Exception:
                digest = ""
            try:
                size = item.stat().st_size
            except Exception:
                size = 0
            files.append(
                FileEntry(
                    file_path=item,
                    file_name=item.name,
                    file_sha256=digest,
                    size=size,
                    suffix=item.suffix.lower(),
                )
            )
        file_signature = tuple(sorted((f.file_sha256, f.size, f.suffix) for f in files))
        entries.append(
            FolderEntry(
                folder=folder,
                manifest_path=manifest_path,
                manifest=manifest,
                top_level=top_level,
                agency_raw=agency_raw,
                agency_canonical=agency_canonical,
                symbol=symbol,
                record_id=record_id,
                so_den=so_den,
                files=files,
                file_signature=file_signature,
                is_unknown=top_level == "UNKNOWN" or agency_canonical == "UNKNOWN",
                is_quarantine="__quarantine" in folder.parts,
            )
        )
    return entries


def count_empty_dirs(root: Path) -> int:
    total = 0
    for folder in root.rglob("*"):
        if not folder.is_dir():
            continue
        try:
            has_items = any(folder.iterdir())
        except Exception:
            continue
        if not has_items:
            total += 1
    return total


def build_folder_priority(entries: list[FolderEntry]) -> list[dict]:
    grouped: dict[str, dict] = {}
    for entry in entries:
        top_level = str(entry.top_level or "").strip()
        if not top_level or top_level.startswith("__"):
            continue
        payload = grouped.setdefault(
            top_level,
            {
                "folder": top_level,
                "group": folder_group(top_level),
                "manifest_count": 0,
                "file_count": 0,
            },
        )
        payload["manifest_count"] += 1
        payload["file_count"] += len(entry.files)

    group_rank = {"agency": 0, "private_party": 1, "other": 2}
    ordered = sorted(
        grouped.values(),
        key=lambda item: (
            group_rank.get(str(item.get("group", "")), 9),
            -int(item.get("file_count", 0) or 0),
            -int(item.get("manifest_count", 0) or 0),
            str(item.get("folder", "")).casefold(),
        ),
    )
    for index, item in enumerate(ordered, 1):
        item["rank"] = index
    return ordered


def build_report(root: Path) -> tuple[dict, list[dict], list[dict]]:
    entries = scan_folder_entries(root)
    summary = Counter()
    findings: list[dict] = []

    by_exact_group: dict[tuple[str, str, tuple[tuple[str, int, str], ...]], list[FolderEntry]] = defaultdict(list)
    by_file_hash: dict[str, list[tuple[FolderEntry, FileEntry]]] = defaultdict(list)

    for entry in entries:
        summary["manifest_dir_count"] += 1
        if not entry.files:
            summary["manifest_only_count"] += 1
        for file_entry in entry.files:
            summary["physical_file_count"] += 1
            by_file_hash[file_entry.file_sha256].append((entry, file_entry))
        if entry.symbol and entry.so_den and entry.file_signature:
            by_exact_group[(entry.symbol, entry.so_den, entry.file_signature)].append(entry)

        if entry.is_unknown:
            summary["unknown_folder_count"] += 1
            findings.append(
                {
                    "type": "unknown_folder",
                    "agency": entry.agency_raw,
                    "symbol": entry.symbol,
                    "record_id": entry.record_id,
                    "so_den": entry.so_den,
                    "folder": str(entry.folder),
                    "detail": json.dumps([f.file_name for f in entry.files], ensure_ascii=False),
                }
            )

        if entry.is_quarantine:
            summary["quarantine_folder_count"] += 1
            findings.append(
                {
                    "type": "quarantine_folder",
                    "agency": entry.agency_raw,
                    "symbol": entry.symbol,
                    "record_id": entry.record_id,
                    "so_den": entry.so_den,
                    "folder": str(entry.folder),
                    "detail": json.dumps([f.file_name for f in entry.files], ensure_ascii=False),
                }
            )

        if entry.top_level and entry.agency_raw:
            top_fold = normalized_folder_label(entry.top_level)
            agency_fold = normalized_folder_label(preferred_folder_name(entry.agency_raw, entry.symbol))
            if top_fold and agency_fold and top_fold != agency_fold:
                summary["folder_manifest_mismatch_count"] += 1
                findings.append(
                    {
                        "type": "folder_manifest_mismatch",
                        "agency": entry.agency_raw,
                        "symbol": entry.symbol,
                        "record_id": entry.record_id,
                        "so_den": entry.so_den,
                        "folder": str(entry.folder),
                        "detail": preferred_folder_name(entry.agency_raw, entry.symbol),
                    }
                )

        if entry.top_level.startswith("So Tai Chinh Thanh pho Ho Chi Minh"):
            bad_files = [f.file_name for f in entry.files if re.search(r"\bTCS\d+\b|TB-TCS\d+|QLDN", f.file_name, re.IGNORECASE)]
            if bad_files:
                summary["so_tai_chinh_suspicious_count"] += 1
                findings.append(
                    {
                        "type": "so_tai_chinh_suspicious",
                        "agency": entry.agency_raw,
                        "symbol": entry.symbol,
                        "record_id": entry.record_id,
                        "so_den": entry.so_den,
                        "folder": str(entry.folder),
                        "detail": json.dumps(bad_files, ensure_ascii=False),
                    }
                )

    for (symbol, so_den, _signature), group_entries in sorted(
        by_exact_group.items(), key=lambda item: (item[0][0], item[0][1])
    ):
        if len(group_entries) < 2:
            continue
        summary["exact_duplicate_group_count"] += 1
        summary["exact_duplicate_extra_folder_count"] += len(group_entries) - 1
        for entry in group_entries:
            findings.append(
                {
                    "type": "exact_duplicate_folder",
                    "agency": entry.agency_canonical,
                    "symbol": symbol,
                    "record_id": entry.record_id,
                    "so_den": so_den,
                    "folder": str(entry.folder),
                    "detail": "",
                }
            )

    same_agency_diff_symbol_seen: set[tuple[str, tuple[str, ...]]] = set()
    cross_agency_seen: set[tuple[str, tuple[str, ...]]] = set()

    for file_hash, group in by_file_hash.items():
        if not file_hash or len(group) < 2:
            continue
        agencies = sorted({entry.agency_canonical for entry, _file in group})
        symbols = sorted({entry.symbol for entry, _file in group})
        so_dens = sorted({entry.so_den for entry, _file in group})
        if len(agencies) == 1 and (len(symbols) > 1 or len(so_dens) > 1):
            identity_pairs = tuple(sorted({f"{entry.symbol}|{entry.so_den}" for entry, _file in group}))
            key = (agencies[0], identity_pairs)
            if key not in same_agency_diff_symbol_seen:
                same_agency_diff_symbol_seen.add(key)
                summary["duplicate_hash_same_agency_diff_symbol_count"] += 1
        elif len(agencies) > 1:
            key = (file_hash, tuple(agencies))
            if key not in cross_agency_seen:
                cross_agency_seen.add(key)
                summary["duplicate_hash_cross_agency_count"] += 1

    summary["empty_dir_count"] = count_empty_dirs(root)
    folder_priority = build_folder_priority(entries)
    return dict(summary), findings, folder_priority


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--root",
        default=r".\processed\VBSTC_PORTAL\NEW_PORTAL\VBDEN_26",
        help="Root VBDEN tree to audit",
    )
    args = parser.parse_args()

    root = Path(args.root).resolve()
    processed_root = root.parents[2]
    logs_dir = processed_root / "logs"
    logs_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    summary, findings, folder_priority = build_report(root)
    csv_path = logs_dir / f"vbden_postrun_audit_{stamp}.csv"
    json_path = logs_dir / f"vbden_postrun_audit_{stamp}.json"
    priority_csv_path = logs_dir / f"vbden_folder_priority_{stamp}.csv"

    fieldnames = ["type", "agency", "symbol", "record_id", "so_den", "folder", "detail"]
    with csv_path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(findings)

    priority_fieldnames = ["rank", "group", "folder", "file_count", "manifest_count"]
    with priority_csv_path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=priority_fieldnames)
        writer.writeheader()
        writer.writerows(folder_priority)

    payload = {
        "root": str(root),
        "summary": summary,
        "finding_count": len(findings),
        "report_csv": str(csv_path),
        "folder_priority_csv": str(priority_csv_path),
        "folder_priority": folder_priority,
        "rows": findings,
    }
    json_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(
        json.dumps(
            {
                "summary": summary,
                "finding_count": len(findings),
                "csv": str(csv_path),
                "folder_priority_csv": str(priority_csv_path),
                "json": str(json_path),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
