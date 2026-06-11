# -*- coding: utf-8 -*-
"""
Safe reset helper for the STC VB Den task.

Default behavior is dry-run. Use --apply to actually delete generated files.
The script only targets task artifacts and keeps source files and user-added
Excel files unless they match the generated naming patterns.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import stat
import subprocess
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable


TASK_DIR = Path(__file__).absolute().parent
if (TASK_DIR / "portable_setup.py").exists():
    WORK_DIR = TASK_DIR
    ROOT_DIR = TASK_DIR
else:
    WORK_DIR = TASK_DIR.parent
    ROOT_DIR = WORK_DIR.parent
GLOBAL_OUTPUT_FILE = ROOT_DIR / "global_output_path.txt"
OUTPUT_CONTAINER_NAME = "VBSTC_PORTAL"
LEGACY_OUTPUT_CONTAINER_NAMES = {"PORTAL_VB_STC"}


@dataclass(frozen=True)
class Action:
    kind: str
    path: Path
    note: str


def _candidate_config_paths() -> list[Path]:
    env_path = os.environ.get("HERMES_AI_CONFIG_PATH") or os.environ.get("STC_CONFIG_PATH")
    candidates: list[Path] = [
        TASK_DIR / "config.json",
        TASK_DIR / "config.local.json",
    ]
    if env_path and os.environ.get("STC_ALLOW_EXTERNAL_CONFIG") == "1":
        candidates.append(Path(env_path).expanduser())
    unique: list[Path] = []
    seen: set[str] = set()
    for candidate in candidates:
        key = str(candidate.expanduser())
        if key in seen:
            continue
        seen.add(key)
        unique.append(candidate.expanduser())
    return unique


def _resolve_config_path() -> Path:
    for candidate in _candidate_config_paths():
        if candidate.exists():
            return candidate
    return _candidate_config_paths()[0]


CONFIG_PATH = _resolve_config_path()


def _load_json(path: Path) -> dict:
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}


def _resolve_path(raw: str, base: Path) -> Path:
    p = Path(raw)
    if not p.is_absolute():
        p = (base / p).resolve()
    return p


def _ensure_output_container(path: Path) -> Path:
    resolved = path.expanduser().resolve()
    if resolved.name.lower() == OUTPUT_CONTAINER_NAME.lower():
        return resolved
    if resolved.name.lower() in {name.lower() for name in LEGACY_OUTPUT_CONTAINER_NAMES}:
        return resolved.parent / OUTPUT_CONTAINER_NAME
    return resolved / OUTPUT_CONTAINER_NAME


def _output_containers(path: Path) -> list[Path]:
    current = _ensure_output_container(path)
    containers = [current]
    parent = current.parent
    for legacy_name in LEGACY_OUTPUT_CONTAINER_NAMES:
        legacy = parent / legacy_name
        if legacy != current:
            containers.append(legacy)
    return containers


def _global_output_files() -> list[Path]:
    candidates = [
        TASK_DIR / "global_output_path.txt",
        WORK_DIR / "global_output_path.txt",
        ROOT_DIR / "global_output_path.txt",
        GLOBAL_OUTPUT_FILE,
    ]
    unique: list[Path] = []
    seen: set[str] = set()
    for path in candidates:
        key = str(path.resolve())
        if key not in seen:
            unique.append(path)
            seen.add(key)
    return unique


def _is_placeholder_path(raw: str, placeholders: set[str]) -> bool:
    text = str(raw or "").strip().replace("\\", "/").lower()
    if not text:
        return True
    normalized = {item.replace("\\", "/").lower() for item in placeholders}
    return text in normalized


def _unique_actions(actions: Iterable[Action]) -> list[Action]:
    out: list[Action] = []
    seen: set[str] = set()
    for action in actions:
        key = str(action.path.resolve())
        if key not in seen:
            out.append(action)
            seen.add(key)
    return out


def _generated_excel_match(name: str) -> bool:
    lower = name.lower()
    return bool(
        re.search(r"(vb den cho xu ly|daily_tasks)", lower) and lower.endswith((".xlsx", ".xlsm"))
    )


def _plan_actions(delete_excel_output: bool, wipe_all_excel: bool) -> list[Action]:
    config = _load_json(CONFIG_PATH)
    checkpoint = _load_json(TASK_DIR / "checkpoint.json")
    download_cfg = config.get("download_manager", {})
    if not isinstance(download_cfg, dict):
        download_cfg = {}
    excel_cfg = config.get("excel_export", {})
    if not isinstance(excel_cfg, dict):
        excel_cfg = {}

    actions: list[Action] = [
        Action("file", TASK_DIR / "checkpoint.json", "task checkpoint"),
        Action("file", TASK_DIR / "checkpoint_vb.json", "legacy task checkpoint"),
        Action("file", WORK_DIR / "checkpoint.json", "work checkpoint"),
        Action("file", WORK_DIR / "checkpoint_vb.json", "legacy work checkpoint"),
        Action("file", TASK_DIR / "crash_log.txt", "runtime crash log"),
        Action("file", TASK_DIR / "adaptive_timing.json", "adaptive timing cache"),
        Action("file", TASK_DIR / "behavior_telemetry.json", "behavior telemetry state"),
        Action("file", TASK_DIR / "behavior_events.csv", "behavior telemetry events"),
        Action("file", TASK_DIR / "performance_metrics.csv", "telemetry csv"),
        *[Action("file", path, "global output pointer") for path in _global_output_files()],
        Action("dir", TASK_DIR / "__pycache__", "python bytecode cache"),
        Action("dir", TASK_DIR / ".ruff_cache", "ruff cache"),
        Action("dir_contents", WORK_DIR / "processed", "year bucket storage root"),
        Action("dir_contents", WORK_DIR / "downloads", "legacy work downloads"),
        Action("dir_contents", WORK_DIR / "output", "legacy work output"),
        Action("dir_contents", TASK_DIR / "downloads", "legacy task downloads"),
        Action("dir_contents", TASK_DIR / "output", "legacy task output"),
        Action("dir_contents", TASK_DIR / "processed", "legacy task processed"),
    ]

    storage_root_raw = (
        download_cfg.get("output_root") or download_cfg.get("storage_root") or download_cfg.get("final_dir")
    )
    if isinstance(storage_root_raw, str) and storage_root_raw.strip():
        for container in _output_containers(_resolve_path(storage_root_raw, WORK_DIR)):
            actions.append(Action("dir_contents", container, "config storage root"))

    download_dir_raw = download_cfg.get("download_dir")
    if isinstance(download_dir_raw, str) and download_dir_raw.strip():
        for container in _output_containers(_resolve_path(download_dir_raw, WORK_DIR)):
            actions.append(Action("dir_contents", container, "config download dir"))

    excel_dir_raw = download_cfg.get("excel_dir") or excel_cfg.get("excel_dir") or excel_cfg.get("output_dir")
    if isinstance(excel_dir_raw, str) and excel_dir_raw.strip() and not _is_placeholder_path(
        excel_dir_raw,
        {".", "./", ".\\", "./output", ".\\output", "output"},
    ):
        for container in _output_containers(_resolve_path(excel_dir_raw, WORK_DIR)):
            actions.append(Action("dir_contents", container, "config excel dir"))

    task_log_dir_raw = download_cfg.get("task_log_dir") or excel_cfg.get("task_log_dir")
    if isinstance(task_log_dir_raw, str) and task_log_dir_raw.strip():
        for container in _output_containers(_resolve_path(task_log_dir_raw, WORK_DIR)):
            actions.append(Action("dir_contents", container, "config task log dir"))

    if delete_excel_output:
        # Keep user annotations unless they match task-generated Excel outputs.
        last_saved_dir = checkpoint.get("last_saved_dir")
        if isinstance(last_saved_dir, str) and last_saved_dir.strip():
            for container in _output_containers(_resolve_path(last_saved_dir, WORK_DIR)):
                actions.append(Action("excel_dir", container, "checkpoint output dir"))

        global_output_dir = None
        for global_file in _global_output_files():
            if not global_file.exists():
                continue
            try:
                global_output_dir = Path(global_file.read_text(encoding="utf-8").strip())
                break
            except Exception:
                global_output_dir = None
        if global_output_dir:
            for container in _output_containers(global_output_dir):
                actions.append(Action("excel_dir", container, "global output dir"))

        excel_cfg = config.get("excel_export", {})
        raw_output_dir = excel_cfg.get("output_dir")
        if isinstance(raw_output_dir, str) and raw_output_dir.strip() and raw_output_dir != ".":
            for container in _output_containers(_resolve_path(raw_output_dir, WORK_DIR)):
                actions.append(Action("excel_dir", container, "excel export dir"))

    return _unique_actions(actions)


def _delete_file(path: Path, dry_run: bool) -> bool:
    if not path.exists() or not path.is_file():
        return False
    if dry_run:
        return True
    try:
        path.chmod(stat.S_IWRITE)
    except Exception:
        pass
    if os.name == "nt":
        result = subprocess.run(
            ["cmd", "/c", "del", "/f", "/q", str(path)],
            capture_output=True,
            text=True,
            check=False,
        )
        if result.returncode != 0 and path.exists():
            raise PermissionError(result.stderr.strip() or f"Failed to delete {path}")
    else:
        path.unlink()
    return True


def _rmtree_onerror(func, path_str, exc_info) -> None:
    try:
        os.chmod(path_str, stat.S_IWRITE)
    except Exception:
        pass
    try:
        func(path_str)
    except Exception:
        pass


def _clear_dir_contents(path: Path, dry_run: bool, preserve_excel: bool = False) -> bool:
    if not path.exists() or not path.is_dir():
        return False

    changed = False
    for child in path.iterdir():
        if preserve_excel and child.is_file() and not _generated_excel_match(child.name):
            continue
        changed = True
        if dry_run:
            continue
        if child.is_dir():
            shutil.rmtree(child, onerror=_rmtree_onerror)
        else:
            _delete_file(child, dry_run=False)
    return changed


def _apply_actions(actions: list[Action], dry_run: bool, wipe_all_excel: bool) -> list[str]:
    touched: list[str] = []

    for action in actions:
        if action.kind == "file":
            if _delete_file(action.path, dry_run):
                touched.append(f"FILE  : {action.path} [{action.note}]")
        elif action.kind == "dir":
            if action.path.exists():
                touched.append(f"DIR   : {action.path} [{action.note}]")
                if not dry_run:
                    shutil.rmtree(action.path, onerror=_rmtree_onerror)
        elif action.kind == "dir_contents":
            if _clear_dir_contents(action.path, dry_run=dry_run, preserve_excel=False):
                touched.append(f"CLEAN : {action.path}/* [{action.note}]")
        elif action.kind == "excel_dir":
            if _clear_dir_contents(
                action.path,
                dry_run=dry_run,
                preserve_excel=not wipe_all_excel,
            ):
                touched.append(f"EXCEL : {action.path}/* [{action.note}]")

    return touched


def main() -> int:
    parser = argparse.ArgumentParser(description="Reset generated STC task artifacts safely.")
    parser.add_argument(
        "--apply",
        action="store_true",
        help="Actually delete artifacts. Without this flag the script only prints the plan.",
    )
    parser.add_argument(
        "--delete-excel-output",
        action="store_true",
        help="Also remove generated Excel outputs that match the task naming pattern.",
    )
    parser.add_argument(
        "--wipe-all-excel",
        action="store_true",
        help="Remove all Excel outputs found in the configured output folders, not just generated ones.",
    )
    args = parser.parse_args()

    actions = _plan_actions(
        delete_excel_output=args.delete_excel_output,
        wipe_all_excel=args.wipe_all_excel,
    )
    touched = _apply_actions(actions, dry_run=not args.apply, wipe_all_excel=args.wipe_all_excel)

    mode = "APPLY" if args.apply else "DRY-RUN"
    print(f"[{mode}] Planned/processed artifacts:")
    if touched:
        for line in touched:
            print(f"- {line}")
    else:
        print("- Nothing matched.")

    if not args.apply:
        print("")
        print("Re-run with --apply to delete the listed items.")
        print("Use --delete-excel-output only if you also want generated Excel files removed.")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
