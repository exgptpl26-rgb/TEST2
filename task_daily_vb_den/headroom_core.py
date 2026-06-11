#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Local Headroom-style context packer for STC VB Den.

Builds a compact AI-friendly snapshot from the live project state so tools or
operators do not have to feed large logs/checkpoints into prompts.
"""

from __future__ import annotations

import argparse
import json
import os
import re
from collections import deque
from datetime import datetime
from pathlib import Path
from typing import Any


ROOT = Path(__file__).resolve().parent
OUT_DIR = ROOT / ".headroom"
CHECKPOINT = ROOT / "checkpoint_new_portal.json"
PROGRESS = ROOT / "logs" / "task_progress_state.json"
RUNTIME_LOG = ROOT / "logs" / "task_runtime.log"
TELEMETRY = ROOT / "behavior_telemetry.json"
RULES = ROOT / "runtime_rules.txt"
AGENT_RULES = ROOT / "AGENT.md"

DEFAULT_LOG_LINES = 40
DEFAULT_MAX_LINE_LEN = 220
DEFAULT_MAX_SESSIONS = 5
DEFAULT_MAX_PROCESSED_IDS = 12
HANDOFF_PATH = ROOT / "HANDOFF_LATEST.md"

PRESETS = {
    "small": {
        "log_lines": 18,
        "max_line_len": 160,
        "max_sessions": 3,
        "max_processed_ids": 6,
        "agent_rule_limit": 10,
        "runtime_rule_limit": 10,
    },
    "medium": {
        "log_lines": 40,
        "max_line_len": 220,
        "max_sessions": 5,
        "max_processed_ids": 12,
        "agent_rule_limit": 16,
        "runtime_rule_limit": 20,
    },
    "large": {
        "log_lines": 80,
        "max_line_len": 280,
        "max_sessions": 8,
        "max_processed_ids": 20,
        "agent_rule_limit": 24,
        "runtime_rule_limit": 28,
    },
}


def _read_json(path: Path) -> dict[str, Any]:
    if not path.exists():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8", errors="replace"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _safe_text(path: Path) -> str:
    if not path.exists():
        return ""
    return path.read_text(encoding="utf-8", errors="replace")


def _trim_line(text: str, limit: int) -> str:
    text = re.sub(r"\s+", " ", str(text or "")).strip()
    if len(text) <= limit:
        return text
    return text[: max(0, limit - 3)] + "..."


def _extract_agent_rules(limit: int = 16) -> list[str]:
    lines = []
    for raw in _safe_text(AGENT_RULES).splitlines():
        line = raw.strip()
        if line.startswith("- "):
            lines.append(_trim_line(line[2:], 180))
        if len(lines) >= limit:
            break
    return lines


def _extract_runtime_rules(limit: int = 20) -> list[str]:
    out: list[str] = []
    for raw in _safe_text(RULES).splitlines():
        line = raw.strip()
        if not line or line.startswith("//"):
            continue
        out.append(_trim_line(line, 180))
        if len(out) >= limit:
            break
    return out


def _checkpoint_summary(payload: dict[str, Any], max_ids: int) -> dict[str, Any]:
    processed_ids = payload.get("processed_ids") or []
    summary = {
        "processed_count": len(processed_ids) if isinstance(processed_ids, list) else 0,
        "processed_id_sample": processed_ids[:max_ids] if isinstance(processed_ids, list) else [],
        "last_stage": payload.get("last_stage", ""),
        "total_tasks": payload.get("total_tasks"),
        "portal_flow": payload.get("portal_flow_label") or payload.get("portal_flow_slug"),
        "scrape_export_mode": payload.get("scrape_export_mode"),
        "selected_modes": payload.get("selected_modes"),
        "login_step": payload.get("login_step"),
        "last_scraped_page": payload.get("last_scraped_page"),
        "scraped_rows": payload.get("scraped_rows"),
        "scraped_duplicates": payload.get("scraped_duplicates"),
        "last_saved_dir": payload.get("last_saved_dir"),
        "last_updated": payload.get("last_updated"),
    }
    date_scope = payload.get("date_scope")
    if isinstance(date_scope, dict):
        summary["date_scope"] = {
            "mode": date_scope.get("mode"),
            "enabled": date_scope.get("enabled"),
            "days": date_scope.get("days"),
            "anchor_date": date_scope.get("anchor_date"),
        }
    return summary


def _progress_summary(payload: dict[str, Any]) -> dict[str, Any]:
    keep = (
        "stage",
        "summary",
        "detail",
        "level",
        "current",
        "total",
        "updated_iso",
        "record_id",
        "symbol",
        "agency",
        "last_result",
        "last_output",
        "last_issue",
        "portal_current",
        "page_current",
        "keep_count",
        "skip_count",
        "ok_count",
        "error_count",
        "download_handled_count",
        "eta_text",
    )
    return {key: payload.get(key) for key in keep if key in payload}


def _telemetry_summary(payload: dict[str, Any], max_sessions: int) -> dict[str, Any]:
    out: dict[str, Any] = {"updated_at": payload.get("updated_at", "")}
    portals = payload.get("portals")
    if not isinstance(portals, dict):
        return out

    compact_portals = {}
    for portal_id, portal_payload in portals.items():
        if not isinstance(portal_payload, dict):
            continue
        sessions = portal_payload.get("sessions") or []
        compact_sessions = []
        for item in sessions[-max_sessions:]:
            if not isinstance(item, dict):
                continue
            compact_sessions.append(
                {
                    "session_id": item.get("session_id"),
                    "started_at": item.get("started_at"),
                    "status": item.get("status"),
                    "ended_at": item.get("ended_at", ""),
                    "detail": _trim_line(item.get("detail", ""), 140),
                    "download_attempts": item.get("download_attempts"),
                    "download_success": item.get("download_success"),
                    "download_failure": item.get("download_failure"),
                }
            )
        compact_portals[portal_id] = {
            "portal_name": portal_payload.get("portal_name"),
            "portal_url": portal_payload.get("portal_url"),
            "recent_sessions": compact_sessions,
        }
    out["portals"] = compact_portals
    return out


def _log_tail(lines: int, max_line_len: int) -> list[str]:
    if not RUNTIME_LOG.exists():
        return []
    wanted_markers = (
        "[RunMode]",
        "[ResumeMode]",
        "[ProgressMonitor]",
        "[Browser]",
        "[LoginTrace]",
        "[Entrypoint] Crash",
        "Traceback",
        "ERROR",
        "WARNING",
    )
    tail: deque[str] = deque(maxlen=max(lines * 3, 60))
    with RUNTIME_LOG.open("r", encoding="utf-8", errors="replace") as handle:
        for raw in handle:
            tail.append(raw.rstrip("\r\n"))

    filtered: list[str] = []
    seen: set[str] = set()
    for raw in reversed(tail):
        line = _trim_line(raw, max_line_len)
        if not line:
            continue
        if not any(marker in line for marker in wanted_markers):
            continue
        if line in seen:
            continue
        filtered.append(line)
        seen.add(line)
        if len(filtered) >= lines:
            break
    filtered.reverse()
    return filtered


def build_context_pack(
    *,
    log_lines: int = DEFAULT_LOG_LINES,
    max_line_len: int = DEFAULT_MAX_LINE_LEN,
    max_sessions: int = DEFAULT_MAX_SESSIONS,
    max_processed_ids: int = DEFAULT_MAX_PROCESSED_IDS,
    agent_rule_limit: int = 16,
    runtime_rule_limit: int = 20,
    preset: str = "medium",
) -> dict[str, Any]:
    checkpoint = _read_json(CHECKPOINT)
    progress = _read_json(PROGRESS)
    telemetry = _read_json(TELEMETRY)

    return {
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "project": "task_daily_vb_den",
        "purpose": "compact_ai_context",
        "preset": preset,
        "core_files": {
            "checkpoint": str(CHECKPOINT),
            "progress_state": str(PROGRESS),
            "runtime_log": str(RUNTIME_LOG),
            "telemetry": str(TELEMETRY),
            "runtime_rules": str(RULES),
            "agent_rules": str(AGENT_RULES),
        },
        "checkpoint": _checkpoint_summary(checkpoint, max_processed_ids),
        "progress": _progress_summary(progress),
        "telemetry": _telemetry_summary(telemetry, max_sessions),
        "runtime_rules_sample": _extract_runtime_rules(runtime_rule_limit),
        "agent_rules_sample": _extract_agent_rules(agent_rule_limit),
        "runtime_log_tail": _log_tail(log_lines, max_line_len),
    }


def write_outputs(pack: dict[str, Any]) -> tuple[Path, Path]:
    OUT_DIR.mkdir(exist_ok=True)
    json_path = OUT_DIR / "project_context.json"
    md_path = OUT_DIR / "project_context.md"
    json_path.write_text(json.dumps(pack, ensure_ascii=False, indent=2), encoding="utf-8")

    checkpoint = pack.get("checkpoint", {})
    progress = pack.get("progress", {})
    lines = [
        "# Project Context Pack",
        "",
        f"- Generated: {pack.get('generated_at', '')}",
        f"- Project: {pack.get('project', '')}",
        f"- Preset: {pack.get('preset', '')}",
        "",
        "## Checkpoint",
        f"- Processed count: {checkpoint.get('processed_count', 0)}",
        f"- Last stage: {checkpoint.get('last_stage', '')}",
        f"- Total tasks: {checkpoint.get('total_tasks', '')}",
        f"- Last scraped page: {checkpoint.get('last_scraped_page', '')}",
        f"- Scraped rows: {checkpoint.get('scraped_rows', '')}",
        f"- Login step: {checkpoint.get('login_step', '')}",
        f"- Last updated: {checkpoint.get('last_updated', '')}",
        "",
        "## Progress",
        f"- Stage: {progress.get('stage', '')}",
        f"- Summary: {progress.get('summary', '')}",
        f"- Detail: {progress.get('detail', '')}",
        f"- Result: {progress.get('last_result', '')}",
        f"- Output: {progress.get('last_output', '')}",
        f"- ETA: {progress.get('eta_text', '')}",
        "",
        "## Runtime Log Tail",
    ]
    for item in pack.get("runtime_log_tail", []):
        lines.append(f"- {item}")
    lines.extend(["", "## Agent Rules Sample"])
    for item in pack.get("agent_rules_sample", []):
        lines.append(f"- {item}")
    md_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return json_path, md_path


def update_handoff(pack: dict[str, Any], md_path: Path) -> None:
    checkpoint = pack.get("checkpoint", {})
    progress = pack.get("progress", {})
    summary = [
        "# Runtime Handoff",
        "",
        f"- Updated: {pack.get('generated_at', '')}",
        f"- Context pack: `{md_path}`",
        f"- Preset: `{pack.get('preset', '')}`",
        f"- Stage: `{progress.get('stage', checkpoint.get('last_stage', ''))}`",
        f"- Summary: {progress.get('summary', '')}",
        f"- Detail: {progress.get('detail', '')}",
        f"- Output: `{progress.get('last_output', '')}`",
        f"- Processed count: `{checkpoint.get('processed_count', 0)}`",
        "",
        "## AI Entry",
        "",
        "Read these files first:",
        f"- `{md_path}`",
        f"- `{CHECKPOINT}`",
        f"- `{PROGRESS}`",
        "",
        "Default policy: do not read the full repo or full runtime log first.",
        "Only expand to raw files/logs when the user explicitly asks to re-read from scratch or when the compact context is insufficient.",
        "",
    ]
    HANDOFF_PATH.write_text("\n".join(summary), encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Build compact local AI context pack.")
    parser.add_argument("--preset", choices=sorted(PRESETS.keys()), default="medium")
    parser.add_argument("--log-lines", type=int, default=None)
    parser.add_argument("--max-line-len", type=int, default=None)
    parser.add_argument("--max-sessions", type=int, default=None)
    parser.add_argument("--max-processed-ids", type=int, default=None)
    args = parser.parse_args()

    preset = PRESETS[args.preset]

    pack = build_context_pack(
        log_lines=max(10, args.log_lines or preset["log_lines"]),
        max_line_len=max(80, args.max_line_len or preset["max_line_len"]),
        max_sessions=max(1, args.max_sessions or preset["max_sessions"]),
        max_processed_ids=max(3, args.max_processed_ids or preset["max_processed_ids"]),
        agent_rule_limit=preset["agent_rule_limit"],
        runtime_rule_limit=preset["runtime_rule_limit"],
        preset=args.preset,
    )
    json_path, md_path = write_outputs(pack)
    update_handoff(pack, md_path)
    print(f"[headroom-core] wrote {json_path}")
    print(f"[headroom-core] wrote {md_path}")
    print(f"[headroom-core] updated {HANDOFF_PATH}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
