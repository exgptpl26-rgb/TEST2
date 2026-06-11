from __future__ import annotations

import argparse
import csv
import hashlib
import json
import os
import re
import subprocess
import tempfile
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from agency_normalization import agency_match_key, compact_agency_key, resolve_agency_name


DOC_SUFFIXES = {".pdf", ".doc", ".docx", ".zip"}
MANIFEST_NAME = "_download_manifest.json"
HYPERLINK_RE = re.compile(r'=HYPERLINK\("([^"]+)"', re.IGNORECASE)
TRAILING_COPY_RE = re.compile(r"^(?P<stem>.+?)_\((?P<idx>\d+)\)$")


def clean_text(value: object) -> str:
    return str(value or "").strip()


def normalize_key(value: object) -> str:
    return re.sub(r"[^a-z0-9]+", "", clean_text(value).lower())


def extract_formula_path(raw: object) -> Path | None:
    text = clean_text(raw)
    if not text:
        return None
    match = HYPERLINK_RE.search(text)
    if not match:
        return None
    return Path(match.group(1).replace("\\\\", "\\"))


def read_json(path: Path) -> dict:
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except Exception:
        return {}


def write_json(path: Path, payload: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def doc_sort_key(path: Path) -> tuple[int, str]:
    priority = {
        ".pdf": 0,
        ".docx": 1,
        ".doc": 2,
        ".zip": 3,
    }.get(path.suffix.lower(), 9)
    return (priority, path.name.casefold())


def file_stem_without_copy_suffix(path: Path) -> str:
    stem = path.stem
    match = TRAILING_COPY_RE.match(stem)
    return match.group("stem") if match else stem


def list_doc_files(folder: Path) -> list[Path]:
    try:
        files = [
            item
            for item in folder.iterdir()
            if item.is_file() and item.name != MANIFEST_NAME and item.suffix.lower() in DOC_SUFFIXES
        ]
    except Exception:
        return []
    return sorted(files, key=doc_sort_key)


@dataclass
class AuditRow:
    record_id: str
    so_den: str
    so_ky_hieu: str
    agency_raw: str
    status: str
    tridrecord: str
    download_formula: str
    download_path: Path


def load_audit_rows(audit_path: Path, vbden_root: Path) -> list[AuditRow]:
    rows: list[AuditRow] = []
    with audit_path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.reader(handle)
        next(reader, None)
        for raw in reader:
            if len(raw) < 13:
                continue
            file_path = extract_formula_path(raw[12])
            if file_path is None:
                continue
            try:
                file_path.relative_to(vbden_root)
            except Exception:
                continue
            rows.append(
                AuditRow(
                    record_id=clean_text(raw[0]),
                    so_den=clean_text(raw[1]),
                    so_ky_hieu=clean_text(raw[2]),
                    agency_raw=clean_text(raw[3]),
                    status=clean_text(raw[5]),
                    tridrecord=clean_text(raw[10]),
                    download_formula=clean_text(raw[12]),
                    download_path=file_path,
                )
            )
    return rows


def choose_primary_file(folder: Path, desired_file: Path, existing_manifest: dict) -> tuple[Path | None, str]:
    files = list_doc_files(folder)
    if not files:
        return None, "no_doc_files"

    if desired_file.exists() and desired_file.is_file():
        return desired_file, "formula_exact"

    desired_same_name = folder / desired_file.name
    if desired_same_name.exists() and desired_same_name.is_file():
        return desired_same_name, "folder_exact"

    desired_stem = file_stem_without_copy_suffix(desired_file)
    for candidate in files:
        if candidate.suffix.lower() != desired_file.suffix.lower():
            continue
        if file_stem_without_copy_suffix(candidate) == desired_stem:
            return candidate, "formula_copy_fallback"

    manifest_path = Path(clean_text(existing_manifest.get("file_path", "")))
    if manifest_path.exists() and manifest_path.is_file():
        for candidate in files:
            if str(candidate.resolve()) == str(manifest_path.resolve()):
                return candidate, "manifest_exact"

    return files[0], "folder_first_doc"


def choose_row_for_folder(folder: Path, rows: list[AuditRow], existing_manifest: dict, files: list[Path]) -> tuple[AuditRow, list[dict]]:
    top_folder = folder.parent.name
    top_match_key = agency_match_key(top_folder)
    top_compact = compact_agency_key(top_folder)
    manifest_record_id = clean_text(existing_manifest.get("record_id", ""))
    manifest_symbol = normalize_key(existing_manifest.get("so_ky_hieu", ""))
    manifest_so_den = normalize_key(existing_manifest.get("so_den", ""))
    manifest_signature = compact_agency_key(existing_manifest.get("signature", ""))
    file_name_compacts = [compact_agency_key(path.name) for path in files]
    scored: list[tuple[tuple[int, int, int, int, int, int, int], AuditRow, dict]] = []

    for row in rows:
        target_name = clean_text(resolve_agency_name(row.agency_raw, row.so_ky_hieu) or row.agency_raw)
        resolved_match = int(bool(target_name) and agency_match_key(target_name) == top_match_key)
        raw_match = int(bool(row.agency_raw) and compact_agency_key(row.agency_raw) == top_compact)
        symbol_match = int(bool(manifest_symbol) and normalize_key(row.so_ky_hieu) == manifest_symbol)
        so_den_match = int(bool(manifest_so_den) and normalize_key(row.so_den) == manifest_so_den)
        record_match = int(bool(manifest_record_id) and row.record_id == manifest_record_id)
        raw_compact = compact_agency_key(row.agency_raw)
        signature_match = int(bool(raw_compact) and raw_compact in manifest_signature)
        file_name_match = int(bool(raw_compact) and any(raw_compact in name for name in file_name_compacts))
        score = (
            resolved_match,
            raw_match,
            symbol_match,
            so_den_match,
            record_match,
            signature_match,
            file_name_match,
        )
        scored.append(
            (
                score,
                row,
                {
                    "record_id": row.record_id,
                    "so_den": row.so_den,
                    "so_ky_hieu": row.so_ky_hieu,
                    "agency_raw": row.agency_raw,
                    "resolved_target": target_name,
                    "score": {
                        "resolved_match": resolved_match,
                        "raw_match": raw_match,
                        "symbol_match": symbol_match,
                        "so_den_match": so_den_match,
                        "record_match": record_match,
                        "signature_match": signature_match,
                        "file_name_match": file_name_match,
                    },
                },
            )
        )

    scored.sort(key=lambda item: (item[0], item[1].record_id), reverse=True)
    return scored[0][1], [item[2] for item in scored]


def prune_empty_dirs(root: Path) -> int:
    removed = 0
    for folder in sorted((path for path in root.rglob("*") if path.is_dir()), key=lambda item: len(item.parts), reverse=True):
        try:
            next(folder.iterdir())
            continue
        except StopIteration:
            pass
        except Exception:
            continue
        try:
            folder.rmdir()
            removed += 1
        except Exception:
            continue
    return removed


def remove_stale_folders_powershell(paths: list[Path]) -> dict:
    if not paths:
        return {"removed": 0, "failed": [], "stdout": ""}

    with tempfile.NamedTemporaryFile("w", encoding="utf-8", suffix=".txt", delete=False) as handle:
        temp_list = Path(handle.name)
        for path in paths:
            handle.write(str(path) + "\n")

    script = f"""
$ErrorActionPreference = 'Continue'
$paths = Get-Content -LiteralPath '{temp_list}'
$removed = 0
$failed = @()
foreach ($target in $paths) {{
  if ([string]::IsNullOrWhiteSpace($target)) {{ continue }}
  if (-not (Test-Path -LiteralPath $target)) {{ continue }}
  Get-ChildItem -LiteralPath $target -Force -Recurse -ErrorAction SilentlyContinue | ForEach-Object {{
    try {{ $_.Attributes = 'Normal' }} catch {{}}
  }}
  try {{ (Get-Item -LiteralPath $target -Force).Attributes = 'Directory' }} catch {{}}
  try {{
    Remove-Item -LiteralPath $target -Recurse -Force -ErrorAction Stop
    $removed++
  }} catch {{
    $failed += $target
  }}
}}
[pscustomobject]@{{ removed = $removed; failed = $failed }} | ConvertTo-Json -Depth 4 -Compress
"""
    try:
        result = subprocess.run(
            ["powershell", "-NoProfile", "-Command", script],
            capture_output=True,
            text=True,
            check=False,
        )
        payload = json.loads(result.stdout.strip() or "{}") if result.stdout.strip() else {}
        if not isinstance(payload, dict):
            payload = {}
        payload["stdout"] = result.stdout.strip()
        if result.stderr:
            payload["stderr"] = result.stderr.strip()
        return {
            "removed": int(payload.get("removed", 0) or 0),
            "failed": list(payload.get("failed", []) or []),
            "stdout": payload.get("stdout", ""),
            "stderr": payload.get("stderr", ""),
        }
    finally:
        try:
            temp_list.unlink()
        except Exception:
            pass


def inventory_counts(root: Path) -> dict:
    doc_files = [path for path in root.rglob("*") if path.is_file() and path.suffix.lower() in DOC_SUFFIXES]
    manifests = list(root.rglob(MANIFEST_NAME))
    return {
        "doc_files": len(doc_files),
        "doc_folders": len({path.parent for path in doc_files}),
        "manifests": len(manifests),
        "empty_dirs": sum(1 for path in root.rglob("*") if path.is_dir() and not any(path.iterdir())),
    }


def build_reconciliation(root: Path, audit_rows: list[AuditRow]) -> dict:
    rows_by_folder: dict[Path, list[AuditRow]] = defaultdict(list)
    for row in audit_rows:
        rows_by_folder[row.download_path.parent].append(row)

    keep_folders = set(rows_by_folder.keys())
    actual_doc_files = [path for path in root.rglob("*") if path.is_file() and path.suffix.lower() in DOC_SUFFIXES]
    actual_doc_folders = {path.parent for path in actual_doc_files}
    stale_folders = sorted(actual_doc_folders - keep_folders, key=lambda item: str(item).casefold())

    keep_payloads: list[dict] = []
    conflict_rows: list[dict] = []
    missing_keep_paths: list[dict] = []

    for folder in sorted(keep_folders, key=lambda item: str(item).casefold()):
        rows = rows_by_folder[folder]
        manifest_path = folder / MANIFEST_NAME
        existing_manifest = read_json(manifest_path)
        files = list_doc_files(folder)
        selected_row, scored_rows = choose_row_for_folder(folder, rows, existing_manifest, files)
        primary_file, primary_reason = choose_primary_file(folder, selected_row.download_path, existing_manifest)
        if not primary_file:
            missing_keep_paths.append(
                {
                    "folder": str(folder),
                    "record_id": selected_row.record_id,
                    "so_den": selected_row.so_den,
                    "so_ky_hieu": selected_row.so_ky_hieu,
                    "agency_raw": selected_row.agency_raw,
                    "reason": primary_reason,
                }
            )
            continue

        if not selected_row.download_path.exists():
            missing_keep_paths.append(
                {
                    "folder": str(folder),
                    "record_id": selected_row.record_id,
                    "so_den": selected_row.so_den,
                    "so_ky_hieu": selected_row.so_ky_hieu,
                    "agency_raw": selected_row.agency_raw,
                    "reason": primary_reason,
                    "missing_formula_path": str(selected_row.download_path),
                    "resolved_file": str(primary_file),
                }
            )

        if len(rows) > 1:
            conflict_rows.append(
                {
                    "folder": str(folder),
                    "selected_record_id": selected_row.record_id,
                    "selected_agency": selected_row.agency_raw,
                    "selected_path": str(primary_file),
                    "candidates": scored_rows,
                }
            )

        keep_payloads.append(
            {
                "folder": folder,
                "manifest_path": manifest_path,
                "files": files,
                "primary_file": primary_file,
                "primary_reason": primary_reason,
                "selected_row": selected_row,
                "existing_manifest": existing_manifest,
                "scored_rows": scored_rows,
            }
        )

    return {
        "keep_payloads": keep_payloads,
        "keep_folders": keep_folders,
        "stale_folders": stale_folders,
        "actual_doc_files": actual_doc_files,
        "conflict_rows": conflict_rows,
        "missing_keep_paths": missing_keep_paths,
    }


def refresh_manifest(payload: dict, timestamp: str) -> dict:
    row: AuditRow = payload["selected_row"]
    primary_file: Path = payload["primary_file"]
    files: list[Path] = payload["files"]
    existing_manifest: dict = payload["existing_manifest"]
    folder: Path = payload["folder"]

    file_sha = sha256(primary_file)
    resolved_agency = clean_text(resolve_agency_name(row.agency_raw, row.so_ky_hieu) or "")
    manifest_payload = dict(existing_manifest)
    manifest_payload.update(
        {
            "saved_filename": primary_file.name,
            "file_path": str(primary_file),
            "file_sha256": file_sha,
            "file_size_kb": round(primary_file.stat().st_size / 1024, 1),
            "attachment_count": len(files),
            "record_id": row.record_id,
            "tridrecord": row.tridrecord,
            "so_den": row.so_den,
            "so_ky_hieu": row.so_ky_hieu,
            "agency": row.agency_raw or clean_text(existing_manifest.get("agency", "")) or folder.parent.name,
            "resolved_agency": resolved_agency or folder.parent.name,
            "folder_agency": folder.parent.name,
            "audit_status": row.status,
            "download_path_formula": f'=HYPERLINK("{primary_file}", "Mở File")',
            "all_files": [path.name for path in files],
            "refreshed_at": timestamp,
        }
    )
    manifest_payload.setdefault("created_at", clean_text(existing_manifest.get("created_at", "")) or timestamp)
    manifest_payload.setdefault("download_mode", clean_text(existing_manifest.get("download_mode", "")) or "individual_single")
    manifest_payload.setdefault("bundle_saved_filename", clean_text(existing_manifest.get("bundle_saved_filename", "")))
    manifest_payload.setdefault("bundle_file_path", clean_text(existing_manifest.get("bundle_file_path", "")))
    return manifest_payload


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--root", required=True)
    parser.add_argument("--audit", required=True)
    parser.add_argument("--apply", action="store_true")
    parser.add_argument("--delete-stale", action="store_true")
    args = parser.parse_args()

    vbden_root = Path(args.root).resolve()
    audit_path = Path(args.audit).resolve()
    report_dir = audit_path.parent
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    report_path = report_dir / f"cleanup_vbden26_report_{timestamp}.json"
    stale_list_path = report_dir / f"cleanup_vbden26_stale_folders_{timestamp}.txt"

    audit_rows = load_audit_rows(audit_path, vbden_root)
    reconciliation = build_reconciliation(vbden_root, audit_rows)
    before_counts = inventory_counts(vbden_root)

    refreshed_count = 0
    if args.apply:
        for payload in reconciliation["keep_payloads"]:
            manifest_payload = refresh_manifest(payload, timestamp)
            write_json(payload["manifest_path"], manifest_payload)
            refreshed_count += 1

    stale_folders: list[Path] = reconciliation["stale_folders"]
    stale_list_path.write_text(
        "\n".join(str(path) for path in stale_folders),
        encoding="utf-8",
    )

    deletion_result = {"removed": 0, "failed": [], "stdout": "", "stderr": ""}
    pruned_empty_dirs = 0
    if args.apply and args.delete_stale:
        deletion_result = remove_stale_folders_powershell(stale_folders)
        pruned_empty_dirs = prune_empty_dirs(vbden_root)

    after_counts = inventory_counts(vbden_root)

    summary = Counter()
    summary["audit_rows_with_download_path"] = len(audit_rows)
    summary["keep_folders"] = len(reconciliation["keep_folders"])
    summary["stale_folders"] = len(stale_folders)
    summary["missing_keep_paths"] = len(reconciliation["missing_keep_paths"])
    summary["conflict_folders"] = len(reconciliation["conflict_rows"])
    summary["refreshed_manifests"] = refreshed_count
    summary["deleted_stale_folders"] = int(deletion_result.get("removed", 0) or 0)
    summary["failed_stale_deletions"] = len(deletion_result.get("failed", []) or [])
    summary["pruned_empty_dirs"] = pruned_empty_dirs

    report = {
        "created_at": timestamp,
        "vbden_root": str(vbden_root),
        "audit_path": str(audit_path),
        "apply": bool(args.apply),
        "delete_stale": bool(args.delete_stale),
        "summary": dict(summary),
        "counts_before": before_counts,
        "counts_after": after_counts,
        "missing_keep_paths": reconciliation["missing_keep_paths"],
        "conflict_rows": reconciliation["conflict_rows"],
        "failed_stale_deletions": deletion_result.get("failed", []),
        "stale_list_path": str(stale_list_path),
        "stale_folder_sample": [str(path) for path in stale_folders[:50]],
    }
    write_json(report_path, report)
    print(json.dumps({"report_path": str(report_path), "summary": report["summary"], "counts_after": after_counts}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
