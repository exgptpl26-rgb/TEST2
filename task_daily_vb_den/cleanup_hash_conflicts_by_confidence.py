from __future__ import annotations

import csv
import json
import os
import shutil
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parent
NEW_PORTAL_ROOT = ROOT / "processed" / "VBSTC_PORTAL" / "NEW_PORTAL"
VBDEN_ROOT = NEW_PORTAL_ROOT / "VBDEN_26"
AUDIT_DIR = NEW_PORTAL_ROOT / "DS ho so can xu ly"
LOG_DIR = ROOT / "logs"
BACKUP_ROOT = ROOT / "backup" / "hash_conflict_confidence_cleanup"
MANIFEST_NAME = "_download_manifest.json"
MIN_WINNER_SCORE = int(os.environ.get("HASH_CONFLICT_MIN_WINNER_SCORE", "4") or "4")


def clean_text(value: object) -> str:
    return str(value or "").strip()


def normalize_key(value: object) -> str:
    text = clean_text(value).lower()
    return "".join(ch for ch in text if ch.isalnum())


def popup_guard_hits_object(raw_value: object) -> dict:
    if isinstance(raw_value, dict):
        return raw_value
    text = clean_text(raw_value)
    if not text:
        return {}
    try:
        payload = json.loads(text)
    except Exception:
        return {}
    return payload if isinstance(payload, dict) else {}


def popup_guard_confidence_score(status_value: object, hits_value: object) -> int:
    status = clean_text(status_value).lower()
    hits = popup_guard_hits_object(hits_value)
    score = 0
    if "matched_primary" in status:
        score += 7
    elif "matched_exact_symbol_context" in status:
        score += 6
    elif "matched_fallback_symbol" in status or "matched_secondary_symbol" in status:
        score += 5
    elif "matched_fallback_so_den" in status or "matched_secondary_so_den" in status:
        score += 4
    elif "matched_exact_row_download_control" in status:
        score += 2
    if bool(hits.get("so_ky_hieu")):
        score += 2
    if bool(hits.get("agency")):
        score += 1
    if bool(hits.get("so_den")):
        score += 1
    return score


@dataclass
class AuditInfo:
    record_id: str
    popup_guard_status: str
    popup_guard_hits: object
    score: int


@dataclass
class ManifestEntry:
    manifest_path: Path
    folder_path: Path
    file_path: Path
    file_sha256: str
    record_id: str
    so_den: str
    so_ky_hieu: str
    agency: str
    popup_guard_status: str
    popup_guard_hits: object
    score: int

    @property
    def business_key(self) -> tuple[str, str]:
        return (normalize_key(self.so_den), normalize_key(self.so_ky_hieu))


def latest_audit_csv() -> Path:
    candidates = sorted(AUDIT_DIR.glob("*_popup_guard_audit.csv"), key=lambda p: p.stat().st_mtime)
    if not candidates:
        raise FileNotFoundError(f"No popup guard audit CSV found in {AUDIT_DIR}")
    return candidates[-1]


def workbook_from_audit(audit_path: Path) -> Path:
    stem = audit_path.name.replace("_popup_guard_audit.csv", ".xlsx")
    candidate = audit_path.with_name(stem)
    if candidate.exists():
        return candidate
    books = sorted(AUDIT_DIR.glob("*.xlsx"), key=lambda p: p.stat().st_mtime)
    if not books:
        raise FileNotFoundError(f"No workbook found in {AUDIT_DIR}")
    return books[-1]


def load_audit_scores(audit_path: Path) -> dict[str, AuditInfo]:
    scores: dict[str, AuditInfo] = {}
    with audit_path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        for row in reader:
            record_id = clean_text(row.get("Record ID", ""))
            if not record_id:
                continue
            status = clean_text(row.get("popup_guard_status", ""))
            hits = row.get("popup_guard_hits", "")
            scores[record_id] = AuditInfo(
                record_id=record_id,
                popup_guard_status=status,
                popup_guard_hits=hits,
                score=popup_guard_confidence_score(status, hits),
            )
    return scores


def scan_manifests(audit_scores: dict[str, AuditInfo]) -> list[ManifestEntry]:
    entries: list[ManifestEntry] = []
    for manifest_path in sorted(VBDEN_ROOT.rglob(MANIFEST_NAME), key=lambda p: str(p).lower()):
        if "__quarantine" in manifest_path.parts:
            continue
        try:
            payload = json.loads(manifest_path.read_text(encoding="utf-8"))
        except Exception:
            continue
        file_sha256 = clean_text(payload.get("file_sha256", "")).lower()
        file_path = Path(clean_text(payload.get("file_path", "")))
        record_id = clean_text(payload.get("record_id", ""))
        so_den = clean_text(payload.get("so_den", ""))
        so_ky_hieu = clean_text(payload.get("so_ky_hieu", ""))
        agency = clean_text(payload.get("agency", ""))
        if not file_sha256 or not record_id or not file_path.exists():
            continue
        audit = audit_scores.get(record_id)
        status = clean_text(payload.get("popup_guard_status", ""))
        hits = payload.get("popup_guard_hits", {})
        score = popup_guard_confidence_score(status, hits)
        if audit is not None:
            status = audit.popup_guard_status or status
            hits = audit.popup_guard_hits or hits
            score = audit.score
        entries.append(
            ManifestEntry(
                manifest_path=manifest_path,
                folder_path=manifest_path.parent,
                file_path=file_path,
                file_sha256=file_sha256,
                record_id=record_id,
                so_den=so_den,
                so_ky_hieu=so_ky_hieu,
                agency=agency,
                popup_guard_status=status,
                popup_guard_hits=hits,
                score=score,
            )
        )
    return entries


def choose_conflict_actions(entries: list[ManifestEntry]) -> tuple[list[dict], list[dict]]:
    grouped: dict[str, list[ManifestEntry]] = defaultdict(list)
    for entry in entries:
        grouped[entry.file_sha256].append(entry)

    actions: list[dict] = []
    skipped: list[dict] = []
    for digest, group in grouped.items():
        unique_keys = {entry.business_key for entry in group if any(entry.business_key)}
        if len(unique_keys) < 2:
            continue
        ranked = sorted(
            group,
            key=lambda item: (
                item.score,
                clean_text(item.popup_guard_status),
                item.record_id,
            ),
            reverse=True,
        )
        winner = ranked[0]
        losers = ranked[1:]
        if not losers:
            continue
        second_score = losers[0].score
        winner_clear = winner.score >= MIN_WINNER_SCORE and winner.score > second_score
        if not winner_clear:
            skipped.append(
                {
                    "digest": digest,
                    "reason": "ambiguous_or_low_confidence",
                    "winner_record_id": winner.record_id,
                    "winner_score": winner.score,
                    "second_score": second_score,
                    "records": [entry.record_id for entry in ranked],
                }
            )
            continue
        for loser in losers:
            if loser.score >= winner.score:
                skipped.append(
                    {
                        "digest": digest,
                        "reason": "tie_after_winner_check",
                        "winner_record_id": winner.record_id,
                        "winner_score": winner.score,
                        "loser_record_id": loser.record_id,
                        "loser_score": loser.score,
                    }
                )
                continue
            actions.append(
                {
                    "digest": digest,
                    "winner_record_id": winner.record_id,
                    "winner_so_den": winner.so_den,
                    "winner_so_ky_hieu": winner.so_ky_hieu,
                    "winner_score": winner.score,
                    "winner_status": winner.popup_guard_status,
                    "loser_record_id": loser.record_id,
                    "loser_so_den": loser.so_den,
                    "loser_so_ky_hieu": loser.so_ky_hieu,
                    "loser_score": loser.score,
                    "loser_status": loser.popup_guard_status,
                    "folder_path": str(loser.folder_path),
                    "manifest_path": str(loser.manifest_path),
                    "file_path": str(loser.file_path),
                }
            )
    return actions, skipped


def quarantine_folders(actions: list[dict], stamp: str) -> tuple[list[dict], list[dict]]:
    moved: list[dict] = []
    failed: list[dict] = []
    run_root = BACKUP_ROOT / stamp
    run_root.mkdir(parents=True, exist_ok=True)
    seen_folders: set[str] = set()

    for action in actions:
        folder = Path(action["folder_path"])
        folder_key = str(folder).lower()
        if folder_key in seen_folders:
            continue
        seen_folders.add(folder_key)
        if not folder.exists():
            failed.append({**action, "error": "folder_missing"})
            continue
        rel = folder.relative_to(VBDEN_ROOT)
        target = run_root / rel
        target.parent.mkdir(parents=True, exist_ok=True)
        try:
            if target.exists():
                shutil.rmtree(target)
            shutil.move(str(folder), str(target))
            moved.append({**action, "backup_path": str(target)})
        except Exception as exc:
            failed.append({**action, "error": str(exc)})
    return moved, failed


def mark_workbook_for_redownload(workbook_path: Path, moved_rows: list[dict]) -> dict:
    loser_ids = sorted({clean_text(item.get("loser_record_id", "")) for item in moved_rows if clean_text(item.get("loser_record_id", ""))})
    if not loser_ids:
        return {"updated_rows": 0, "record_ids": []}

    target_set = set(loser_ids)
    workbook = load_workbook(workbook_path)
    updated_rows = 0
    matched_rows: list[dict] = []

    for sheet in workbook.worksheets:
        header_map = {
            clean_text(sheet.cell(1, col).value): col for col in range(1, sheet.max_column + 1)
        }
        record_id_col = header_map.get("Record ID") or header_map.get("Record_ID")
        delete_col = header_map.get("Xoá dữ liệu") or header_map.get("XoÃ¡ dá»¯ liá»‡u")
        status_col = header_map.get("status")
        file_col = header_map.get("file download")
        path_col = header_map.get("download_path")
        if not record_id_col or not delete_col:
            continue
        for row_idx in range(2, sheet.max_row + 1):
            record_id = clean_text(sheet.cell(row_idx, record_id_col).value)
            if record_id not in target_set:
                continue
            sheet.cell(row_idx, delete_col).value = "CO"
            if file_col:
                sheet.cell(row_idx, file_col).value = ""
            if path_col:
                sheet.cell(row_idx, path_col).value = ""
            if status_col:
                sheet.cell(row_idx, status_col).value = "Pending rebuild (hash conflict cleanup)"
            updated_rows += 1
            matched_rows.append(
                {
                    "sheet": sheet.title,
                    "row": row_idx,
                    "record_id": record_id,
                }
            )

    workbook.save(workbook_path)
    return {"updated_rows": updated_rows, "record_ids": loser_ids, "matched_rows": matched_rows}


def write_reports(
    *,
    stamp: str,
    audit_path: Path,
    workbook_path: Path,
    all_entries: list[ManifestEntry],
    actions: list[dict],
    skipped: list[dict],
    moved: list[dict],
    failed: list[dict],
    workbook_update: dict,
) -> Path:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    report_path = LOG_DIR / f"hash_conflict_confidence_cleanup_{stamp}.json"
    csv_path = LOG_DIR / f"hash_conflict_confidence_cleanup_{stamp}.csv"
    payload = {
        "created_at": stamp,
        "audit_path": str(audit_path),
        "workbook_path": str(workbook_path),
        "vbden_root": str(VBDEN_ROOT),
        "manifest_count": len(all_entries),
        "candidate_cleanup_count": len(actions),
        "moved_count": len(moved),
        "failed_count": len(failed),
        "skipped_conflict_count": len(skipped),
        "workbook_update": workbook_update,
        "moved": moved,
        "failed": failed,
        "skipped": skipped,
    }
    report_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    fieldnames = [
        "digest",
        "winner_record_id",
        "winner_so_den",
        "winner_so_ky_hieu",
        "winner_score",
        "winner_status",
        "loser_record_id",
        "loser_so_den",
        "loser_so_ky_hieu",
        "loser_score",
        "loser_status",
        "folder_path",
        "backup_path",
    ]
    with csv_path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        writer.writeheader()
        for row in moved:
            writer.writerow({key: row.get(key, "") for key in fieldnames})
    return report_path


def main() -> None:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    audit_path = latest_audit_csv()
    workbook_path = workbook_from_audit(audit_path)
    audit_scores = load_audit_scores(audit_path)
    entries = scan_manifests(audit_scores)
    actions, skipped = choose_conflict_actions(entries)
    moved, failed = quarantine_folders(actions, stamp)
    workbook_update = mark_workbook_for_redownload(workbook_path, moved)
    report_path = write_reports(
        stamp=stamp,
        audit_path=audit_path,
        workbook_path=workbook_path,
        all_entries=entries,
        actions=actions,
        skipped=skipped,
        moved=moved,
        failed=failed,
        workbook_update=workbook_update,
    )
    print(
        json.dumps(
            {
                "report_path": str(report_path),
                "moved_count": len(moved),
                "failed_count": len(failed),
                "skipped_conflict_count": len(skipped),
                "workbook_updated_rows": int(workbook_update.get("updated_rows", 0) or 0),
            },
            ensure_ascii=False,
        )
    )


if __name__ == "__main__":
    main()
