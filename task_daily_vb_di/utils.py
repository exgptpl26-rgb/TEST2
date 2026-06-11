import asyncio
from copy import copy, deepcopy
import difflib
import glob
import json
import logging
import math
import os
import re
import shutil
import time
import unicodedata
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
from playwright.async_api import Locator, Page

from agency_normalization import canonical_agency_from_symbol

# Configure logging to match Tree & Layer standards.
_TASK_DIR = Path(__file__).absolute().parent
_LOG_DIR = _TASK_DIR / "logs"
_LOG_DIR.mkdir(parents=True, exist_ok=True)
_LOG_FILE = _LOG_DIR / "task_runtime.log"
_LOG_KEEP_DAYS = 30
_LOG_SUMMARY_MAX_LINES = 40
_RUNTIME_RULES_FILES = (
    _TASK_DIR / "runtime_rules.txt",
    _TASK_DIR / "runtime_rules.jsonc",
)
_DEFAULT_EXCEL_FORMAT_RULES = {
    "baseline_column": "trích yếu",
    "data_font_size": 9,
    "header_font_size": 10,
    "tracelog_font_size": 9,
    "van_ban_tra_loi_font_size": 7,
    "van_ban_tra_loi_column_width": 20,
    "van_ban_tra_loi_preview_limit": 16,
    "van_ban_tra_loi_comment_min_length": 12,
    "van_ban_tra_loi_comment_width": 520,
    "van_ban_tra_loi_comment_height": 260,
    "tracelog_comment_width": 520,
    "tracelog_comment_height": 260,
    "generic_comment_width": 420,
    "generic_comment_height": 200,
    "min_row_height": 18,
    "max_row_height": 120,
    "row_height_per_line": 13.5,
    "row_extra_padding": 4,
    "baseline_chars_per_width_unit": 1.12,
    "row_autofit_extra_columns": [],
    "autofit_rows_after_user_format": True,
    "preserve_user_column_widths": True,
    "stt_auto_fit_tight": True,
    "stt_min_width": 4,
    "stt_max_width": 7,
    "tracelog_column_width": 18,
    "download_column_width": 26,
    "comment_min_length": 28,
    "comment_author": "HermesAI",
    "comment_mode_by_column": {
        "tracelog": "comment_always",
        "ly do ket thuc van ban": "comment_always",
        "chuyen xu ly": "comment_always",
        "van ban tra loi": "comment_always",
        "tra lai vb": "comment_always",
    },
}
_LEGACY_EXCEL_COLUMN_WIDTHS = {
    "dailytasks": {
        "STT": 4.0,
        "Số đến": 8.0,
        "Hình thức": 12.0,
        "ký hiệu": 17.0,
        "trích yếu": 50.0,
        "cơ quan ban hành": 50.0,
        "ngày đến": 21.0,
        "hạn xử lý": 17.0,
        "tracelog": 18.0,
        "file download": 26.0,
        "lý do kết thúc văn bản": 18.0,
        "Trả lại VB": 12.0,
        "Chuyển xử lý": 14.0,
        "Văn bản trả lời": 26.0,
        "Xoá dữ liệu": 12.0,
        "Record ID": 16.0,
        "deadline_days_display": 23.0,
        "ngay_van_ban_col": 18.0,
        "download_path": 50.0,
        "status": 9.0,
        "tridrecord": 12.0,
        "flyid": 9.0,
        "Bot_Metadata": 50.0,
        "page_scraped": 14.0,
        "page_row_index": 16.0,
        "raw_row_order": 15.0,
        "han_xu_ly_color_raw": 50.0,
        "portal_deadline_color_raw": 50.0,
        "portal_color_label": 20.0,
        "_sort_priority": 16.0,
        "_sort_deadline_days": 21.0,
        "_sort_agency": 38.0,
        "_duplicate_exact_key": 50.0,
        "_duplicate_cluster_key": 29.0,
        "_duplicate_fields": 29.0,
        "_duplicate_any": 16.0,
        "__full_internal_tracelog": 50.0,
        "__full_internal_ly_do_ket_thuc_van_ban": 40.0,
        "__full_internal_record_id": 27.0,
    },
    "vbdaxuly": {
        "STT": 5.0,
        "Số đến": 8.0,
        "Hình thức": 16.0,
        "ký hiệu": 27.0,
        "trích yếu": 50.0,
        "cơ quan ban hành": 50.0,
        "ngày đến": 21.0,
        "hạn xử lý": 41.0,
        "tracelog": 18.0,
        "file download": 26.0,
        "lý do kết thúc văn bản": 18.0,
        "Trả lại VB": 12.0,
        "Chuyển xử lý": 14.0,
        "Văn bản trả lời": 26.0,
        "Xoá dữ liệu": 12.0,
        "Record ID": 16.0,
        "deadline_days_display": 23.0,
        "ngay_van_ban_col": 18.0,
        "download_path": 15.0,
        "status": 29.0,
        "tridrecord": 12.0,
        "flyid": 9.0,
        "Bot_Metadata": 50.0,
        "page_scraped": 14.0,
        "page_row_index": 16.0,
        "raw_row_order": 15.0,
        "han_xu_ly_color_raw": 50.0,
        "portal_deadline_color_raw": 50.0,
        "portal_color_label": 20.0,
        "_sort_priority": 16.0,
        "_sort_deadline_days": 21.0,
        "_sort_agency": 40.0,
        "_duplicate_exact_key": 50.0,
        "_duplicate_cluster_key": 50.0,
        "_duplicate_fields": 49.0,
        "_duplicate_any": 16.0,
        "__full_internal_tracelog": 50.0,
        "__full_internal_ly_do_ket_thuc_van_ban": 40.0,
        "__full_internal_record_id": 27.0,
        "BOT tự xử lý": 14.0,
    },
}


def _resolve_real_python_executable(gui: bool = False) -> str:
    """Prefer the base interpreter over the venv redirector stub on Windows."""
    import sys

    candidates = []
    base_exec = str(getattr(sys, "_base_executable", "") or "").strip()
    current_exec = str(sys.executable or "").strip()
    for candidate in (base_exec, current_exec):
        if candidate:
            candidates.append(os.path.abspath(candidate))

    if gui:
        for candidate in candidates:
            base_name = os.path.basename(candidate).lower()
            if base_name == "pythonw.exe" and os.path.exists(candidate):
                return candidate
            if base_name == "python.exe":
                gui_candidate = os.path.join(os.path.dirname(candidate), "pythonw.exe")
                if os.path.exists(gui_candidate):
                    return gui_candidate

    for candidate in candidates:
        if os.path.exists(candidate):
            return candidate
    return base_exec or current_exec or "python"
_DEFAULT_EXCEL_COLOR_RULES = {
    "deadline_red_fill": "F8CBAD",
    "deadline_light_fill": "E7E6E6",
    "deadline_black_fill": "D9EAD3",
    "mapped_border": "000000",
    "soft_border": "D9D9D9",
    "duplicate_fill": "FFF2CC",
    "summary_title_fill": "1F4E78",
    "summary_metric_fill": "D9EAF7",
    "summary_title_font": "FFFFFF",
    "summary_metric_font": "1F1F1F",
    "report_header_fill": "1B3A4B",
    "report_title_fill": "0F2533",
    "report_sub_fill": "DDEBF7",
    "report_filter_fill": "E2F0D9",
    "report_light_fill": "F8FBFC",
    "report_card_fill": "F4F7FA",
    "report_accent_fill": "D9EAD3",
    "report_border": "D9D9D9",
    "report_title_font": "FFFFFF",
    "report_header_font": "FFFFFF",
    "report_data_font": "1F1F1F",
    "report_note_font": "666666",
    "report_card_label_font": "666666",
    "report_card_value_font": "1B3A4B",
}

def _parse_runtime_log_timestamp(line: str) -> datetime | None:
    try:
        return datetime.strptime(line[:19], "%Y-%m-%d %H:%M:%S")
    except Exception:
        return None


def _summarize_previous_runtime_issues(
    log_path: Path, *, keep_days: int = _LOG_KEEP_DAYS, max_lines: int = _LOG_SUMMARY_MAX_LINES
) -> list[str]:
    if not log_path.exists():
        return []
    cutoff = datetime.now() - timedelta(days=max(1, keep_days))
    summary: list[str] = []
    seen: set[str] = set()
    keywords = (
        " - ERROR - ",
        " - WARNING - ",
        "STOP ALL",
        "Hard stop",
        "Traceback",
        "Soft stop",
        "Khong tim thay",
        "KhÃ´ng tÃ¬m tháº¥y",
        "retry",
        "skip",
    )
    try:
        for raw_line in log_path.read_text(encoding="utf-8", errors="ignore").splitlines():
            timestamp = _parse_runtime_log_timestamp(raw_line)
            if timestamp is None or timestamp < cutoff:
                continue
            if not any(keyword.lower() in raw_line.lower() for keyword in keywords):
                continue
            compact = raw_line.strip()
            if compact in seen:
                continue
            seen.add(compact)
            summary.append(compact)
    except Exception:
        return []
    return summary[-max(1, max_lines) :]


def _cleanup_legacy_runtime_log_artifacts(log_dir: Path) -> None:
    patterns = ("task_runtime.log.*",)
    for pattern in patterns:
        for path in log_dir.glob(pattern):
            try:
                if path.is_file():
                    path.unlink()
            except Exception:
                continue


def _seed_runtime_log_file(log_path: Path) -> None:
    prior_issues = _summarize_previous_runtime_issues(log_path)
    header_lines = [
        f"# STC runtime log reset at {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"# Keep window: {_LOG_KEEP_DAYS} days | Single active runtime log",
    ]
    if prior_issues:
        header_lines.append("# Recent issue notes carried forward:")
        header_lines.extend(f"# - {line}" for line in prior_issues)
    else:
        header_lines.append("# Recent issue notes carried forward: none")
    header_lines.append("")
    try:
        log_path.write_text("\n".join(header_lines), encoding="utf-8")
    except Exception:
        pass


_cleanup_legacy_runtime_log_artifacts(_LOG_DIR)
_seed_runtime_log_file(_LOG_FILE)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(_LOG_FILE, mode="a", encoding="utf-8"),
    ],
    force=True,
)
logger = logging.getLogger("STC_Utils")
logger.info("[Log] Runtime log enabled: %s", _LOG_FILE)


class STCSoftStopRequested(RuntimeError):
    """Raised when the user requested a safe stop during a long synchronous IO phase."""


def _soft_stop_request_path_from_env() -> str:
    return str(os.environ.get("STC_STOP_REQUEST_PATH", "") or "").strip()


def _read_soft_stop_request_from_env() -> dict:
    path = _soft_stop_request_path_from_env()
    if not path or not os.path.exists(path):
        return {}
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except Exception:
        return {}


def _check_soft_stop_requested_from_env(
    *,
    phase: str,
    detail: str = "",
    current: int | None = None,
    total: int | None = None,
) -> None:
    request = _read_soft_stop_request_from_env()
    if not request:
        return
    requested_at = str(request.get("requested_at", "") or "").strip()
    requested_by = str(request.get("requested_by", "") or "").strip()
    message = f"Soft stop requested during {phase}"
    if detail:
        message += f" | {detail}"
    try:
        update_status_context(
            stage="StopRequested",
            current=current,
            total=total,
            summary="Da nhan lenh dung mem | Soft stop requested",
            detail=message,
            level="WARNING",
            extras={"last_issue": message, "last_result": "Soft stop requested"},
        )
    except Exception:
        pass
    raise STCSoftStopRequested(
        f"{message} | requested_at={requested_at or 'unknown'} | requested_by={requested_by or 'unknown'}"
    )


def _strip_jsonc_comments(text: str) -> str:
    text = re.sub(r"/\*.*?\*/", "", text, flags=re.DOTALL)
    lines = []
    for line in text.splitlines():
        in_string = False
        escaped = False
        cut_at = None
        for idx, ch in enumerate(line):
            if escaped:
                escaped = False
                continue
            if ch == "\\":
                escaped = True
                continue
            if ch == '"':
                in_string = not in_string
                continue
            if not in_string and line[idx : idx + 2] == "//":
                cut_at = idx
                break
        lines.append(line[:cut_at] if cut_at is not None else line)
    return "\n".join(lines)


def _runtime_rules_file() -> Path:
    txt_path, legacy_path = _RUNTIME_RULES_FILES
    if txt_path.exists():
        return txt_path
    if legacy_path.exists():
        try:
            shutil.copy2(legacy_path, txt_path)
            return txt_path
        except Exception as exc:
            logger.debug("[Rules] Could not mirror runtime_rules.jsonc to txt: %s", exc)
            return legacy_path
    return txt_path


def _load_runtime_rule_payload() -> dict:
    rules_path = _runtime_rules_file()
    try:
        if rules_path.exists():
            payload = json.loads(_strip_jsonc_comments(rules_path.read_text(encoding="utf-8")))
            return payload if isinstance(payload, dict) else {}
    except Exception as exc:
        logger.debug("[Rules] Using default runtime rules in utils: %s", exc)
    return {}


def _excel_format_rules() -> dict:
    rules = dict(_DEFAULT_EXCEL_FORMAT_RULES)
    try:
        configured = _load_runtime_rule_payload().get("excel_format", {})
        if isinstance(configured, dict):
            rules.update(configured)
    except Exception as exc:
        logger.debug("[ExcelFormat] Using default format rules: %s", exc)
    return rules


def _excel_color_rules() -> dict:
    rules = dict(_DEFAULT_EXCEL_COLOR_RULES)
    try:
        configured = _load_runtime_rule_payload().get("excel_colors", {})
        if isinstance(configured, dict):
            rules.update(configured)
    except Exception as exc:
        logger.debug("[ExcelColors] Using default color rules: %s", exc)
    return rules


def _processed_sheet_logic_rules() -> dict:
    rules = {
        "strict_processed_only": True,
        "allow_missing_move": False,
        "missing_move_threshold_runs": 3,
    }
    try:
        configured = _load_runtime_rule_payload().get("processed_sheet_logic", {})
        if isinstance(configured, dict):
            rules.update(configured)
    except Exception as exc:
        logger.debug("[ProcessedSheetLogic] Using default rules: %s", exc)
    try:
        rules["strict_processed_only"] = bool(rules.get("strict_processed_only", True))
        rules["allow_missing_move"] = bool(rules.get("allow_missing_move", False))
        rules["missing_move_threshold_runs"] = max(
            1, int(round(float(rules.get("missing_move_threshold_runs", 3))))
        )
    except Exception:
        rules["strict_processed_only"] = True
        rules["allow_missing_move"] = False
        rules["missing_move_threshold_runs"] = 3
    return rules


def _safe_hex_color(value: object, default: str) -> str:
    text = str(value or "").strip().lstrip("#").upper()
    return text if re.fullmatch(r"[0-9A-F]{6}", text) else default


def _safe_float(value, default: float) -> float:
    try:
        if value is None:
            return default
        return float(value)
    except Exception:
        return default


def _normalized_header(value: object) -> str:
    text = unicodedata.normalize("NFD", str(value or "").lower())
    return "".join(ch for ch in text if unicodedata.category(ch) != "Mn")


def _legacy_excel_width_map(sheet_title: object) -> dict[str, float]:
    return _LEGACY_EXCEL_COLUMN_WIDTHS.get(_normalize_text(sheet_title), {})


def _candidate_config_paths() -> list[Path]:
    task_dir = Path(__file__).absolute().parent
    env_path = os.environ.get("HERMES_AI_CONFIG_PATH") or os.environ.get("STC_CONFIG_PATH")
    candidates: list[Path] = [
        task_dir / "config.json",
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


def resolve_config_path() -> Path:
    for candidate in _candidate_config_paths():
        if candidate.exists():
            return candidate
    return _candidate_config_paths()[0]


def _config_secret_paths() -> list[Path]:
    task_dir = Path(__file__).absolute().parent
    env_secret_path = os.environ.get("STC_SECRET_CONFIG_PATH")
    candidates: list[Path] = [
        task_dir / "config.secrets.json",
    ]
    if env_secret_path:
        candidates.append(Path(env_secret_path).expanduser())
    unique: list[Path] = []
    seen: set[str] = set()
    for candidate in candidates:
        key = str(candidate.expanduser())
        if key in seen:
            continue
        seen.add(key)
        unique.append(candidate.expanduser())
    return unique


def _deep_merge_dict(base: dict, override: dict) -> dict:
    merged = dict(base)
    for key, value in (override or {}).items():
        if isinstance(value, dict) and isinstance(merged.get(key), dict):
            merged[key] = _deep_merge_dict(merged[key], value)
        else:
            merged[key] = value
    return merged


CONFIG_PATH = resolve_config_path()


class _SafeFormatDict(dict):
    def __missing__(self, key):
        return ""


def _preferred_ui_font_family(root, preferred: str = "Tahoma", fallback: str = "Arial") -> str:
    """Pick a readable UI font with a safe fallback."""
    try:
        import tkinter.font as tkfont

        families = set(tkfont.families(root))
        return preferred if preferred in families else fallback
    except Exception:
        return fallback


_LEAN_EMPTY_VALUES = {"nan", "none", "null"}
_CONTROL_CHAR_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_MOJIBAKE_SUSPECT_CODEPOINTS = {
    0x00C2,
    0x00C3,
    0x00C4,
    0x00BA,
    0x00BB,
    0x00BC,
    0x00BD,
    0x00BE,
    0x00BF,
    0x0192,
    0x2018,
    0x2019,
    0x201C,
    0x201D,
    0x2013,
    0x2014,
    0x2026,
}
_MOJIBAKE_LITERAL_REPLACEMENTS = {
    "VÃ„Æ’n bÃ¡ÂºÂ£n Ã„â€˜Ã¡ÂºÂ¿n": "VÄƒn báº£n Ä‘áº¿n",
    "LÃ¡Â»â€”i tÃ¡ÂºÂ£i": "Lá»—i táº£i",
    "BÃ¡Â»Â qua": "Bá» qua",
    "bÃƒÂ¡o": "bÃ¡o",
    "Ã„â€˜ÃƒÂ£": "Ä‘Ã£",
    "vÃ¡ÂºÂ­t lÃƒÂ½": "váº­t lÃ½",
    "thÃƒ nh": "thÃ nh",
    "cÃƒÂ´ng": "cÃ´ng",
}


def _build_cp1252_inverse_map() -> dict[str, int]:
    mapping: dict[str, int] = {}
    for raw in range(256):
        b = bytes([raw])
        try:
            ch = b.decode("cp1252")
        except Exception:
            ch = b.decode("latin1")
        mapping[ch] = raw
    return mapping


_CP1252_CHAR_TO_BYTE = _build_cp1252_inverse_map()


def _mojibake_suspect_count(text: str) -> int:
    score = 0
    for ch in text:
        code = ord(ch)
        if ch == "\ufffd":
            score += 4
        elif 0x80 <= code <= 0x9F:
            score += 3
        elif code in _MOJIBAKE_SUSPECT_CODEPOINTS:
            score += 1
    return score


def _try_utf8_repair_from_cp1252(text: str) -> str:
    raw = bytearray()
    for ch in text:
        byte_val = _CP1252_CHAR_TO_BYTE.get(ch)
        if byte_val is None:
            return text
        raw.append(byte_val)
    try:
        fixed = bytes(raw).decode("utf-8", errors="strict")
    except Exception:
        return text
    return fixed if _mojibake_suspect_count(fixed) < _mojibake_suspect_count(text) else text


def _repair_mojibake_text(text: str) -> str:
    if not text or _mojibake_suspect_count(text) <= 0:
        return text

    repaired_parts: list[str] = []
    buffer: list[str] = []

    def flush_buffer() -> None:
        if not buffer:
            return
        chunk = "".join(buffer)
        direct = _try_utf8_repair_from_cp1252(chunk)
        if direct != chunk:
            repaired_parts.append(direct)
        else:
            # Retry token-by-token so one broken token does not block the whole chunk.
            for part in re.split(r"(\s+)", chunk):
                if not part or part.isspace():
                    repaired_parts.append(part)
                else:
                    repaired_parts.append(_try_utf8_repair_from_cp1252(part))
        buffer.clear()

    for ch in text:
        if ch in _CP1252_CHAR_TO_BYTE:
            buffer.append(ch)
        else:
            flush_buffer()
            repaired_parts.append(ch)
    flush_buffer()

    repaired = "".join(repaired_parts)
    for bad, good in _MOJIBAKE_LITERAL_REPLACEMENTS.items():
        repaired = repaired.replace(bad, good)
    return repaired


def lean_raw_value(value) -> str:
    """Normalize portal/Excel ingress data without changing business meaning."""
    if value is None:
        return ""
    text = unicodedata.normalize("NFC", str(value))
    text = _repair_mojibake_text(text)
    text = (
        text.replace("\xa0", " ")
        .replace("\u200b", "")
        .replace("\u200c", "")
        .replace("\u200d", "")
        .replace("\ufeff", "")
    )
    text = _CONTROL_CHAR_RE.sub(" ", text)
    text = re.sub(r"\s+", " ", text).strip()
    if text.lower() in _LEAN_EMPTY_VALUES:
        return ""
    if re.fullmatch(r"-?\d+(?:\.0+)?", text):
        text = text.split(".", 1)[0]
    return text


def _clean_cell_text(value) -> str:
    return lean_raw_value(value)


def _normalize_text(value) -> str:
    text = _clean_cell_text(value)
    if not text:
        return ""
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.lower()
    text = text.replace("Ä‘", "d")
    return re.sub(r"[\s\W_]+", "", text)


_REPORT_DISPLAY_LABEL_MAP = {
    "nguonsheet": "Nguồn sheet",
    "ngayden": "Ngày đến",
    "coquanbanhanh": "Cơ quan ban hành",
    "hinhthuc": "Hình thức",
    "hanxuly": "Hạn xử lý",
    "songayxuly": "Số ngày xử lý",
    "trichyeu": "Trích yếu",
    "soden": "Số đến",
    "kyhieu": "Ký hiệu",
    "tralaivb": "Trả lại VB",
    "chuyenxuly": "Chuyển xử lý",
    "vanbantraloi": "Văn bản trả lời",
    "xoadulieu": "Xoá dữ liệu",
    "namngayden": "Năm ngày đến",
    "namhanxuly": "Năm hạn xử lý",
    "tatca": "Tất cả",
    "tongvanban": "Tổng văn bản",
    "tngvnbn": "Tổng văn bản",
    "songuon": "Số nguồn",
    "sngun": "Số nguồn",
    "datai": "Đã tải",
    "dti": "Đã tải",
    "vbxl": "VB đã xử lý",
}


def _report_display_label(value) -> str:
    text = lean_raw_value(value)
    if not text:
        return ""
    return _REPORT_DISPLAY_LABEL_MAP.get(_normalize_text(text), text)


def _collapse_report_duplicate_columns(frame: pd.DataFrame) -> pd.DataFrame:
    if frame is None or frame.empty:
        return frame.copy() if isinstance(frame, pd.DataFrame) else pd.DataFrame()

    grouped: list[tuple[str, list[int]]] = []
    grouped_index: dict[str, int] = {}
    for pos, raw_col in enumerate(frame.columns):
        display_name = _report_display_label(raw_col) or str(raw_col).strip() or f"Column_{pos + 1}"
        normalized_key = _normalize_text(display_name) or f"column_{pos + 1}"
        if normalized_key not in grouped_index:
            grouped_index[normalized_key] = len(grouped)
            grouped.append((display_name, [pos]))
        else:
            grouped[grouped_index[normalized_key]][1].append(pos)

    collapsed = pd.DataFrame(index=frame.index)
    duplicate_labels: list[str] = []
    for display_name, positions in grouped:
        subset = frame.iloc[:, positions].copy()
        if len(positions) == 1:
            collapsed[display_name] = subset.iloc[:, 0]
            continue
        duplicate_labels.append(display_name)
        normalized_subset = subset.where(~subset.isna(), "")
        normalized_subset = normalized_subset.apply(
            lambda series: series.map(lambda value: "" if _clean_cell_text(value) == "" else value)
        )
        collapsed[display_name] = normalized_subset.bfill(axis=1).iloc[:, 0]

    if duplicate_labels:
        logger.info(
            "[ReportTask] collapsed duplicate display columns: %s",
            ", ".join(dict.fromkeys(duplicate_labels)),
        )
    return collapsed


_EXCEL_VISIBLE_CANONICAL_COLUMNS = [
    "STT",
    "Số đến",
    "Hình thức",
    "ký hiệu",
    "trích yếu",
    "cơ quan ban hành",
    "ngày đến",
    "hạn xử lý",
    "tracelog",
    "file download",
    "lý do kết thúc văn bản",
    "Trả lại VB",
    "Chuyển xử lý",
    "Văn bản trả lời",
    "Xoá dữ liệu",
    "Record ID",
]

_EXCEL_CANONICAL_COLUMN_ALIASES = {
    "STT": ("stt",),
    "Số đến": ("so_den", "so den", "soden", "Sá»‘ Ä‘áº¿n", "S? ??n"),
    "Hình thức": (
        "hinh_thuc_col",
        "hinh_thuc",
        "hinh thuc",
        "loai_van_ban",
        "loaivanban",
        "HÃ¬nh thá»©c",
        "H?nh th?c",
    ),
    "ký hiệu": (
        "so_ky_hieu_col",
        "so_ky_hieu",
        "so ky hieu",
        "Số ký hiệu",
        "Sá»‘ kÃ½ hiá»‡u",
        "kÃ½ hiá»‡u",
        "k? hi?u",
    ),
    "trích yếu": (
        "trich_yeu_col",
        "trich_yeu",
        "trich yeu",
        "Trích yếu",
        "TrÃ­ch yáº¿u",
        "trÃ­ch yáº¿u",
        "tr?ch y?u",
    ),
    "cơ quan ban hành": (
        "don_vi_ban_hanh_col",
        "don_vi_ban_hanh",
        "don vi ban hanh",
        "Cơ quan ban hành",
        "CÆ¡ quan ban hÃ nh",
        "cÆ¡ quan ban hÃ nh",
        "c? quan ban h?nh",
    ),
    "ngày đến": (
        "ngay_den_col",
        "ngay_den",
        "ngay den",
        "Ngày đến",
        "NgÃ y Ä‘áº¿n",
        "ngÃ y Ä‘áº¿n",
        "ng?y ??n",
    ),
    "hạn xử lý": (
        "han_xu_ly_col",
        "han_xu_ly",
        "han xu ly",
        "Hạn xử lý",
        "Háº¡n xá»­ lÃ½",
        "háº¡n xá»­ lÃ½",
        "h?n x? l?",
    ),
    "tracelog": ("Tracelog",),
    "file download": ("download_file", "file_download"),
    "lý do kết thúc văn bản": (
        "ly_do_ket_thuc_vb_col",
        "ly_do_ket_thuc",
        "Lý do kết thúc văn bản",
        "Lí do kết thúc văn bản",
        "LÃ½ do káº¿t thÃºc vÄƒn báº£n",
        "LÃ­ do káº¿t thÃºc vÄƒn báº£n",
        "lÃ­ do káº¿t thÃºc vÄƒn báº£n",
        "l? do k?t th?c v?n b?n",
    ),
    "Trả lại VB": (
        "tra_lai_vb_col",
        "Tra lai VB",
        "Tra lại VB",
        "tráº£ láº¡i vb",
        "Tr? l?i VB",
    ),
    "Chuyển xử lý": (
        "chuyen_xu_ly_col",
        "chuyen_van_ban_col",
        "Chuyen xu ly",
        "Chuyen van ban",
        "Chuyá»ƒn xá»­ lÃ½",
        "chuyá»ƒn xá»­ lÃ½",
        "chuyá»ƒn vÄƒn báº£n",
        "Chuy?n x? l?",
    ),
    "Văn bản trả lời": (
        "van_ban_tra_loi_col",
        "Van ban tra loi",
        "VÄƒn báº£n tráº£ lá»i",
        "vÄƒn báº£n tráº£ lá»i",
        "V?n b?n tr? l?i",
    ),
    "Xoá dữ liệu": (
        "delete_data",
        "xoa_du_lieu",
        "Xóa dữ liệu",
        "XoÃ¡ dá»¯ liá»‡u",
        "XÃ³a dá»¯ liá»‡u",
        "Xo? d? li?u",
    ),
    "Record ID": ("Record_ID", "record_id"),
    "ngay_van_ban_col": (
        "Ngày ban hành",
        "ngày ban hành",
        "ngay ban hanh",
        "NgÃ y ban hÃ nh",
    ),
    "download_path": ("Đường dẫn file lưu", "ÄÆ°á»ng dáº«n file lÆ°u"),
}

_EXCEL_CANONICAL_COLUMN_BY_NORMALIZED_KEY: dict[str, str] = {}
for _canonical_name, _aliases in _EXCEL_CANONICAL_COLUMN_ALIASES.items():
    for _alias in (_canonical_name, *_aliases):
        _normalized_alias = _normalize_text(_alias)
        if _normalized_alias:
            _EXCEL_CANONICAL_COLUMN_BY_NORMALIZED_KEY[_normalized_alias] = _canonical_name


def _canonical_excel_column_name(value) -> str:
    text = _clean_cell_text(value)
    if not text:
        return ""
    return _EXCEL_CANONICAL_COLUMN_BY_NORMALIZED_KEY.get(_normalize_text(text), text)


def _collapse_duplicate_excel_columns(frame: pd.DataFrame) -> pd.DataFrame:
    if frame is None or frame.empty:
        return frame.copy() if isinstance(frame, pd.DataFrame) else pd.DataFrame()

    grouped: list[tuple[str, list[int]]] = []
    grouped_index: dict[str, int] = {}
    for pos, raw_col in enumerate(frame.columns):
        display_name = _canonical_excel_column_name(raw_col) or _clean_cell_text(raw_col) or f"Column_{pos + 1}"
        normalized_key = _normalize_text(display_name) or f"column_{pos + 1}"
        if normalized_key not in grouped_index:
            grouped_index[normalized_key] = len(grouped)
            grouped.append((display_name, [pos]))
        else:
            grouped[grouped_index[normalized_key]][1].append(pos)

    collapsed = pd.DataFrame(index=frame.index)
    duplicate_labels: list[str] = []
    for display_name, positions in grouped:
        subset = frame.iloc[:, positions].copy()
        if len(positions) == 1:
            collapsed[display_name] = subset.iloc[:, 0]
            continue
        duplicate_labels.append(display_name)
        normalized_subset = subset.where(~subset.isna(), "")
        normalized_subset = normalized_subset.apply(
            lambda series: series.map(lambda value: "" if _clean_cell_text(value) == "" else value)
        )
        collapsed[display_name] = normalized_subset.bfill(axis=1).iloc[:, 0]

    if duplicate_labels:
        logger.info(
            "[ExcelExport] collapsed duplicate Excel columns: %s",
            ", ".join(dict.fromkeys(duplicate_labels)),
        )
    return collapsed


def _safe_filename(raw: str, max_len: int = 120) -> str:
    return re.sub(r'[<>:"/\\|?*]', "", _clean_cell_text(raw)).strip()[:max_len]


def is_checkbox_checked(value) -> bool:
    text = _clean_cell_text(value)
    if not text:
        return False
    raw = text.strip().lower()
    normalized = unicodedata.normalize("NFKD", raw)
    normalized = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    compact = re.sub(r"\s+", "", normalized).lower()
    if raw in {"â˜‘", "âœ“", "âœ”", "â˜’"}:
        return True
    if compact in {
        "x",
        "co",
        "chon",
        "xoa",
        "xoadulieu",
        "xoafile",
        "xoadownload",
        "delete",
        "deleted",
        "remove",
        "purge",
        "1",
        "true",
        "yes",
        "on",
        "checked",
        "check",
    }:
        return True
    if compact in {"", "â˜", "khong", "khongxoa", "giu", "giunguyen", "0", "false", "no", "off"}:
        return False
    if "â˜‘" in text or "âœ“" in text or "âœ”" in text:
        return True
    return False


def normalize_checkbox_display(value, checked: str = "XOA", unchecked: str = "") -> str:
    return checked if is_checkbox_checked(value) else unchecked


def _row_value_by_key(row_data: dict, key, default=None):
    if not isinstance(row_data, dict):
        return default
    if key in row_data:
        return row_data.get(key, default)
    cleaned_key = _clean_cell_text(key)
    normalized_key = _normalize_text(cleaned_key)
    for actual_key, actual_value in row_data.items():
        if actual_key == key:
            return actual_value
        actual_clean = _clean_cell_text(actual_key)
        if cleaned_key and actual_clean == cleaned_key:
            return actual_value
        if normalized_key and _normalize_text(actual_clean) == normalized_key:
            return actual_value
    return default


def _pick_first(row_data: dict, *keys, default: str = "") -> str:
    for key in keys:
        value = _row_value_by_key(row_data, key, default=None)
        if _clean_cell_text(value):
            return _clean_cell_text(value)
    return default


def _assign_if_empty(row_data: dict, field_name: str, value) -> bool:
    if _clean_cell_text(row_data.get(field_name, "")):
        return False
    cleaned = _clean_cell_text(value)
    if not cleaned:
        return False
    row_data[field_name] = cleaned
    return True


def build_download_stem(row_data: dict, template: str = None, max_len: int = 180) -> str:
    template = template or "{Record_ID}-{AgencyAbbr}-{Symbol}-{TrimmedTitle}"

    source = {
        "Record_ID": _safe_filename(
            _pick_first(row_data, "Record_ID", "record_id", default=""), max_len=60
        ),
        "AgencyAbbr": _safe_filename(
            abbreviate_agency_name(
                _pick_first(
                    row_data,
                    "AgencyAbbr",
                    "don_vi_ban_hanh_col",
                    "don_vi_ban_hanh",
                    "CÆ¡ quan ban hÃ nh",
                    default="UNKNOWN",
                )
            ),
            max_len=40,
        ),
        "Symbol": _safe_filename(
            _pick_first(
                row_data,
                "Symbol",
                "so_ky_hieu_col",
                "so_ky_hieu",
                "Sá»‘ kÃ½ hiá»‡u",
                default="NOSYMBOL",
            ),
            max_len=60,
        ),
        "TrimmedTitle": _safe_filename(
            _pick_first(
                row_data,
                "TrimmedTitle",
                "trich_yeu_col",
                "trich_yeu",
                "TrÃ­ch yáº¿u",
                default="",
            ),
            max_len=100,
        ),
    }

    stem = template.format_map(_SafeFormatDict(source))
    stem = re.sub(r"[-_ ]{2,}", "-", stem).strip(" -_.")
    return _safe_filename(stem, max_len=max_len) or "download"


def _safe_extract_path(base_dir: str, member: str) -> str:
    base_abs = os.path.abspath(base_dir)
    target = os.path.abspath(os.path.join(base_abs, member))
    if not target.startswith(base_abs + os.sep) and target != base_abs:
        raise ValueError(f"Unsafe zip entry path: {member}")
    return target


def extract_zip_archive(
    zip_path: str, destination_dir: str, preferred_stem: str = None
) -> list[str]:
    if not zipfile.is_zipfile(zip_path):
        return []

    os.makedirs(destination_dir, exist_ok=True)
    extracted_files: list[str] = []

    with zipfile.ZipFile(zip_path, "r") as zf:
        for member in zf.infolist():
            if member.is_dir():
                continue
            target_path = _safe_extract_path(destination_dir, member.filename)
            os.makedirs(os.path.dirname(target_path), exist_ok=True)
            with zf.open(member, "r") as src, open(target_path, "wb") as dst:
                shutil.copyfileobj(src, dst)
            extracted_files.append(target_path)

    if preferred_stem and len(extracted_files) == 1:
        only_file = extracted_files[0]
        ext = os.path.splitext(only_file)[1]
        renamed_target = os.path.join(destination_dir, f"{preferred_stem}{ext}")
        if os.path.abspath(only_file) != os.path.abspath(renamed_target):
            counter = 1
            final_target = renamed_target
            while os.path.exists(final_target):
                final_target = os.path.join(destination_dir, f"{preferred_stem}_({counter}){ext}")
                counter += 1
            os.replace(only_file, final_target)
            extracted_files = [final_target]

    return extracted_files


def _css_color_to_rgb(color_text) -> tuple[int, int, int] | None:
    text = _clean_cell_text(color_text).lower()
    if not text:
        return None
    if text in {"transparent", "inherit", "initial", "unset", "none"}:
        return None
    match = re.search(r"rgba?\((\d+),\s*(\d+),\s*(\d+)", text)
    if match:
        return tuple(int(match.group(i)) for i in range(1, 4))
    match = re.search(r"#([0-9a-f]{6})\b", text)
    if match:
        value = match.group(1)
        return tuple(int(value[i : i + 2], 16) for i in (0, 2, 4))
    match = re.search(r"#([0-9a-f]{3})\b", text)
    if match:
        value = match.group(1)
        return tuple(int(ch * 2, 16) for ch in value)
    return None


def _classify_portal_color(*values) -> str:
    blob = " ".join(_clean_cell_text(v) for v in values if _clean_cell_text(v)).lower()
    if not blob:
        return ""
    normalized_blob = unicodedata.normalize("NFKD", blob)
    normalized_blob = "".join(ch for ch in normalized_blob if not unicodedata.combining(ch))
    normalized_blob = normalized_blob.replace("Ä‘", "d").replace("Ä", "D")
    if any(
        term in normalized_blob
        for term in ("hoa toc", "hoatoc", "red", "crimson", "firebrick", "urgent", "danger")
    ):
        return "Äá»"
    if any(term in normalized_blob for term in ("do", "mau do")):
        return "Äá»"
    if any(term in normalized_blob for term in ("den", "mau den")):
        return "Äen"
    if any(term in normalized_blob for term in ("nhat", "mau nhat")):
        return "Nháº¡t"
    rgb = None
    for value in values:
        rgb = _css_color_to_rgb(value)
        if rgb:
            break
    if rgb:
        r, g, b = rgb
        if r >= 180 and g <= 120 and b <= 120:
            return "Äá»"
        if r <= 90 and g <= 90 and b <= 90:
            return "Äen"
        if r >= 190 and g >= 190 and b >= 190:
            return "Nháº¡t"
        if abs(r - g) < 18 and abs(g - b) < 18 and r >= 150:
            return "Nháº¡t"
    if any(term in normalized_blob for term in ("black", "rgb(0, 0, 0)", "rgb(0,0,0)")):
        return "Äen"
    if any(
        term in normalized_blob
        for term in ("gray", "grey", "silver", "light", "nhat", "muted", "pale")
    ):
        return "Nháº¡t"
    return ""


def _parse_deadline_days(
    value,
    color_hint: str = "",
    *,
    reference_date: date | None = None,
) -> tuple[str, int | None]:
    raw = _clean_cell_text(value)
    color_label = _classify_portal_color(color_hint, raw)
    if not raw:
        return (color_label, None) if color_label else ("", None)

    normalized = unicodedata.normalize("NFKD", raw)
    normalized = "".join(ch for ch in normalized if not unicodedata.combining(ch)).lower()
    urgent_patterns = [
        r"\bhoa toc\b",
        r"\bthuong khan\b",
        r"\bkhan\b",
        r"\bkhan cap\b",
    ]
    if any(re.search(p, normalized) for p in urgent_patterns):
        display = raw
        if color_label and color_label not in display:
            display = f"{color_label} | {display}"
        return display, None

    date_formats = ("%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y-%m-%d", "%d/%m/%y")
    for fmt in date_formats:
        try:
            parsed_date = datetime.strptime(raw, fmt).date()
            days = (parsed_date - datetime.now().date()).days
            date_text = parsed_date.strftime("%d/%m/%Y")
            if days >= 0:
                span_text = f"con {days} ngay"
            else:
                span_text = f"qua han {abs(days)} ngay"
            display = f"{date_text} | {span_text}"
            if color_label:
                display = f"{color_label} | {display}"
            return display, days
        except Exception:
            pass

    m = re.search(r"(-?\d+)\s*(?:ngay|day|d)", normalized)
    if m:
        days = int(m.group(1))
        base_date = reference_date or datetime.now().date()
        estimated_date = base_date + timedelta(days=days)
        display = f"{estimated_date.strftime('%d/%m/%Y')} | {days} ngay"
        if color_label:
            display = f"{color_label} | {display}"
        return display, days

    m2 = re.search(r"con\s+(-?\d+)\s*ngay", normalized)
    if m2:
        days = int(m2.group(1))
        base_date = reference_date or datetime.now().date()
        estimated_date = base_date + timedelta(days=days)
        display = f"{estimated_date.strftime('%d/%m/%Y')} | {days} ngay"
        if color_label:
            display = f"{color_label} | {display}"
        return display, days

    if color_label and color_label not in raw:
        return f"{color_label} | {raw}", None

    return raw, None


def _deadline_color_fill(display_value: object) -> PatternFill | None:
    color_label = _classify_portal_color(display_value)
    color_rules = _excel_color_rules()
    if color_label == "Äá»":
        return PatternFill(
            "solid", fgColor=_safe_hex_color(color_rules.get("deadline_red_fill"), "F8CBAD")
        )
    if color_label == "Nháº¡t":
        return PatternFill(
            "solid", fgColor=_safe_hex_color(color_rules.get("deadline_light_fill"), "E7E6E6")
        )
    if color_label == "Äen":
        return PatternFill(
            "solid", fgColor=_safe_hex_color(color_rules.get("deadline_black_fill"), "D9EAD3")
        )
    return None


def _default_report_task_config() -> dict:
    cfg = {
        "include_sources": {
            "daily_tasks": True,
            "processed": True,
        },
        "source_options": {
            "remove_source_labels": [],
            "additional_source_slices": [
                {
                    "enabled": False,
                    "label": "Nguon bo sung mau",
                    "column": "HÃƒÆ’Ã‚Â¬nh thÃƒÂ¡Ã‚Â»Ã‚Â©c",
                    "mode": "equals",
                    "value": "Cong van",
                }
            ],
        },
        "processed_source_label": "VB Ã„â€˜ÃƒÂ£ xÃ¡Â»Â­ lÃƒÂ½",
        "source_columns": [
            "NguÃ¡Â»â€œn sheet",
            "ngÃƒÂ y Ã„â€˜Ã¡ÂºÂ¿n",
            "cÃ†Â¡ quan ban hÃƒÂ nh",
            "HÃƒÂ¬nh thÃ¡Â»Â©c",
            "hÃ¡ÂºÂ¡n xÃ¡Â»Â­ lÃƒÂ½",
            "SÃ¡Â»â€˜ ngÃƒÂ y xÃ¡Â»Â­ lÃƒÂ½",
            "trÃƒÂ­ch yÃ¡ÂºÂ¿u",
            "Download status",
            "STT",
            "SÃ¡Â»â€˜ Ã„â€˜Ã¡ÂºÂ¿n",
            "kÃƒÂ½ hiÃ¡Â»â€¡u",
            "TrÃ¡ÂºÂ£ lÃ¡ÂºÂ¡i VB",
            "ChuyÃ¡Â»Æ’n xÃ¡Â»Â­ lÃƒÂ½",
            "VÃ„Æ’n bÃ¡ÂºÂ£n trÃ¡ÂºÂ£ lÃ¡Â»Âi",
            "Record ID",
            "XoÃƒÂ¡ dÃ¡Â»Â¯ liÃ¡Â»â€¡u",
            "tracelog",
            "NÃ„Æ’m ngÃƒÂ y Ã„â€˜Ã¡ÂºÂ¿n",
            "NÃ„Æ’m hÃ¡ÂºÂ¡n xÃ¡Â»Â­ lÃƒÂ½",
            "_Match",
        ],
        "extra_source_columns": [],
        "remove_source_columns": [],
        "filter_fields": [
            {
                "label": "NÃ„Æ’m ngÃƒÂ y Ã„â€˜Ã¡ÂºÂ¿n",
                "mode": "equals_dropdown",
                "source_column": "NÃ„Æ’m ngÃƒÂ y Ã„â€˜Ã¡ÂºÂ¿n",
                "default": "TÃ¡ÂºÂ¥t cÃ¡ÂºÂ£",
            },
            {
                "label": "HÃƒÂ¬nh thÃ¡Â»Â©c vÃ„Æ’n bÃ¡ÂºÂ£n",
                "mode": "equals_dropdown",
                "source_column": "HÃƒÂ¬nh thÃ¡Â»Â©c",
                "default": "TÃ¡ÂºÂ¥t cÃ¡ÂºÂ£",
            },
            {
                "label": "CÃ†Â¡ quan ban hÃƒÂ nh",
                "mode": "equals_dropdown",
                "source_column": "cÃ†Â¡ quan ban hÃƒÂ nh",
                "default": "TÃ¡ÂºÂ¥t cÃ¡ÂºÂ£",
            },
            {
                "label": "NgÃƒÂ y Ã„â€˜Ã¡ÂºÂ¿n - tÃ¡Â»Â«",
                "mode": "date_from",
                "source_column": "ngÃƒÂ y Ã„â€˜Ã¡ÂºÂ¿n",
                "default": "",
            },
            {
                "label": "NgÃƒÂ y Ã„â€˜Ã¡ÂºÂ¿n - Ã„â€˜Ã¡ÂºÂ¿n",
                "mode": "date_to",
                "source_column": "ngÃƒÂ y Ã„â€˜Ã¡ÂºÂ¿n",
                "default": "",
            },
            {
                "label": "HÃ¡ÂºÂ¡n xÃ¡Â»Â­ lÃƒÂ½ - tÃ¡Â»Â«",
                "mode": "date_from",
                "source_column": "hÃ¡ÂºÂ¡n xÃ¡Â»Â­ lÃƒÂ½",
                "default": "",
            },
            {
                "label": "HÃ¡ÂºÂ¡n xÃ¡Â»Â­ lÃƒÂ½ - Ã„â€˜Ã¡ÂºÂ¿n",
                "mode": "date_to",
                "source_column": "hÃ¡ÂºÂ¡n xÃ¡Â»Â­ lÃƒÂ½",
                "default": "",
            },
            {
                "label": "NÃ¡Â»â„¢i dung trÃƒÂ­ch yÃ¡ÂºÂ¿u chÃ¡Â»Â©a",
                "mode": "contains",
                "source_column": "trÃƒÂ­ch yÃ¡ÂºÂ¿u",
                "default": "",
            },
        ],
        "chart_visibility_defaults": {
            "agency": "HIEN",
            "document_form": "HIEN",
            "received_date": "HIEN",
            "deadline_date": "HIEN",
            "download_status": "HIEN",
        },
        "top_limits": {
            "agency": 10,
            "document_form": 8,
            "download_status": 6,
        },
        "report_profile": {
            "title": "Incoming Document Report",
            "subtitle": "Flexible template for analytics, presentation, and infographic export",
            "audience": "Leadership / Office Operations",
            "period_label": "User-selected reporting window",
        },
        "report_font_family": "Arial",
        "metric_blocks": [
            {
                "enabled": True,
                "label": "Tong van ban",
                "metric_type": "total_rows",
            },
            {
                "enabled": True,
                "label": "So nguon",
                "metric_type": "unique_count",
                "column": "NguÃƒÂ¡Ã‚Â»Ã¢â‚¬Å“n sheet",
            },
            {
                "enabled": True,
                "label": "Da tai",
                "metric_type": "count_equals",
                "column": "Download status",
                "value": "Da tai",
            },
        ],
        "matrix_blocks": [
            {
                "enabled": False,
                "title": "Matrix mau theo Nguon x Hinh thuc",
                "row_field": "NguÃƒÂ¡Ã‚Â»Ã¢â‚¬Å“n sheet",
                "col_field": "HÃƒÆ’Ã‚Â¬nh thÃƒÂ¡Ã‚Â»Ã‚Â©c",
                "value_mode": "count",
                "value_column": "",
                "top_n_rows": 12,
                "top_n_cols": 8,
                "start_row": 72,
                "start_col": 1,
            }
        ],
        "chart_blocks": [
            {
                "enabled": True,
                "title": "Co quan ban hanh",
                "chart_type": "bar",
                "mode": "category",
                "source_column": "cÃƒâ€ Ã‚Â¡ quan ban hÃƒÆ’Ã‚Â nh",
                "top_n": 10,
                "start_row": 6,
                "start_col": 6,
                "anchor": "J6",
            },
            {
                "enabled": True,
                "title": "Hinh thuc van ban",
                "chart_type": "pie",
                "mode": "category",
                "source_column": "HÃƒÆ’Ã‚Â¬nh thÃƒÂ¡Ã‚Â»Ã‚Â©c",
                "top_n": 8,
                "start_row": 22,
                "start_col": 6,
                "anchor": "J22",
            },
            {
                "enabled": True,
                "title": "Ngay den theo thang",
                "chart_type": "column",
                "mode": "month",
                "source_column": "ngÃƒÆ’Ã‚Â y Ãƒâ€žÃ¢â‚¬ËœÃƒÂ¡Ã‚ÂºÃ‚Â¿n",
                "top_n": 12,
                "start_row": 38,
                "start_col": 6,
                "anchor": "J38",
            },
            {
                "enabled": True,
                "title": "Han xu ly theo thang",
                "chart_type": "line",
                "mode": "month",
                "source_column": "hÃƒÂ¡Ã‚ÂºÃ‚Â¡n xÃƒÂ¡Ã‚Â»Ã‚Â­ lÃƒÆ’Ã‚Â½",
                "top_n": 12,
                "start_row": 54,
                "start_col": 6,
                "anchor": "J54",
            },
        ],
    }
    cfg["processed_source_label"] = "VB đã xử lý"
    cfg["source_columns"] = [
        "Nguồn sheet",
        "ngày đến",
        "cơ quan ban hành",
        "Hình thức",
        "hạn xử lý",
        "trích yếu",
        "Download status",
        "STT",
        "Số đến",
        "ký hiệu",
        "Trả lại VB",
        "Chuyển xử lý",
        "Văn bản trả lời",
        "Record ID",
        "Xoá dữ liệu",
        "tracelog",
        "Năm ngày đến",
        "Năm hạn xử lý",
        "_Match",
    ]
    cfg["filter_fields"] = [
        {
            "label": "Nguồn sheet",
            "mode": "equals_dropdown",
            "source_column": "Nguồn sheet",
            "default": "Tất cả",
        },
        {
            "label": "Năm ngày đến",
            "mode": "equals_dropdown",
            "source_column": "Năm ngày đến",
            "default": "Tất cả",
        },
        {
            "label": "Hình thức văn bản",
            "mode": "equals_dropdown",
            "source_column": "Hình thức",
            "default": "Tất cả",
        },
        {
            "label": "Cơ quan ban hành",
            "mode": "equals_dropdown",
            "source_column": "cơ quan ban hành",
            "default": "Tất cả",
        },
        {
            "label": "Ngày đến - từ",
            "mode": "date_from",
            "source_column": "ngày đến",
            "default": "",
        },
        {
            "label": "Ngày đến - đến",
            "mode": "date_to",
            "source_column": "ngày đến",
            "default": "",
        },
        {
            "label": "Hạn xử lý - từ",
            "mode": "date_from",
            "source_column": "hạn xử lý",
            "default": "",
        },
        {
            "label": "Hạn xử lý - đến",
            "mode": "date_to",
            "source_column": "hạn xử lý",
            "default": "",
        },
        {
            "label": "Nội dung trích yếu chứa",
            "mode": "contains",
            "source_column": "trích yếu",
            "default": "",
        },
    ]
    cfg["report_profile"] = {
        "title": "Incoming Document Management Report",
        "subtitle": "Executive dashboard with source traceability, filterable evidence, and presentation-ready charts",
        "audience": "Leadership / Operations / Document Control",
        "period_label": "Portal-based reporting window",
    }
    cfg["report_font_family"] = "Tahoma"
    cfg["metric_blocks"] = [
        {
            "enabled": True,
            "label": "Tổng văn bản",
            "metric_type": "total_rows",
        },
        {
            "enabled": True,
            "label": "Số nguồn",
            "metric_type": "unique_count",
            "column": "Nguồn sheet",
        },
        {
            "enabled": True,
            "label": "Đã tải",
            "metric_type": "count_equals",
            "column": "Download status",
            "value": "Da tai",
        },
    ]
    cfg["matrix_blocks"] = [
        {
            "enabled": False,
            "title": "Matrix nguồn x hình thức",
            "row_field": "Nguồn sheet",
            "col_field": "Hình thức",
            "value_mode": "count",
            "value_column": "",
            "top_n_rows": 12,
            "top_n_cols": 8,
            "start_row": 72,
            "start_col": 1,
        }
    ]
    cfg["chart_blocks"] = [
        {
            "enabled": True,
            "title": "Cơ quan ban hành",
            "chart_type": "bar",
            "mode": "category",
            "source_column": "cơ quan ban hành",
            "top_n": 10,
            "start_row": 6,
            "start_col": 6,
            "anchor": "J6",
        },
        {
            "enabled": True,
            "title": "Hình thức văn bản",
            "chart_type": "pie",
            "mode": "category",
            "source_column": "Hình thức",
            "top_n": 8,
            "start_row": 22,
            "start_col": 6,
            "anchor": "J22",
        },
        {
            "enabled": True,
            "title": "Ngày đến theo tháng",
            "chart_type": "column",
            "mode": "month",
            "source_column": "ngày đến",
            "top_n": 12,
            "start_row": 38,
            "start_col": 6,
            "anchor": "J38",
        },
        {
            "enabled": True,
            "title": "Hạn xử lý theo tháng",
            "chart_type": "line",
            "mode": "month",
            "source_column": "hạn xử lý",
            "top_n": 12,
            "start_row": 54,
            "start_col": 6,
            "anchor": "J54",
        },
        {
            "enabled": True,
            "title": "Trạng thái tải hồ sơ",
            "chart_type": "column",
            "mode": "category",
            "source_column": "Download status",
            "top_n": 6,
            "start_row": 70,
            "start_col": 6,
            "anchor": "J70",
        },
    ]
    return cfg


def _report_task_guide_text(default_config: dict) -> str:
    cfg = json.loads(json.dumps(default_config, ensure_ascii=False))
    source_columns = cfg.get("source_columns", [])
    chart_blocks = cfg.get("chart_blocks", [])
    if isinstance(source_columns, list) and isinstance(chart_blocks, list) and source_columns:
        fallback_by_index = {
            0: source_columns[2] if len(source_columns) > 2 else source_columns[0],
            1: source_columns[3] if len(source_columns) > 3 else source_columns[0],
            2: source_columns[1] if len(source_columns) > 1 else source_columns[0],
            3: source_columns[4] if len(source_columns) > 4 else source_columns[0],
        }
        for idx, block in enumerate(chart_blocks):
            if not isinstance(block, dict):
                continue
            normalized = _normalize_text(block.get("source_column", ""))
            has_match = False
            for col_name in source_columns:
                if _normalize_text(col_name) == normalized:
                    has_match = True
                    break
            if not has_match and idx in fallback_by_index:
                block["source_column"] = fallback_by_index[idx]

    return "\n".join(
        [
            "# Report Task Guide",
            "# Edit JSON below to customize data sources, filters, metrics, matrix blocks, and charts.",
            "# Valid filter modes: equals_dropdown, equals, date_from, date_to, contains",
            "# include_sources: enable/disable base sources (daily_tasks, processed)",
            "# source_options.remove_source_labels: remove a source by label",
            "# source_options.additional_source_slices: add a derived source with rule",
            "# source_columns: output columns in report source table",
            "# extra_source_columns/remove_source_columns: append/remove columns",
            "# filter_fields: dynamic filter rows shown in report",
            "# chart_visibility_defaults: HIEN or AN for standard charts",
            "# top_limits: top-N rows for ranking blocks",
            "# report_profile: title/subtitle/audience/period label",
            "# report_font_family: report font (recommended: Arial, Segoe UI, Tahoma)",
            "# metric_blocks: KPI blocks (enable/disable per block)",
            "# matrix_blocks: cross-tab blocks (row_field x col_field)",
            "# chart_blocks: custom chart blocks (bar/column/line/pie/circle)",
            "#",
            "# Example - Add a derived source:",
            '# "source_options": {"additional_source_slices": [{"enabled": true, "label": "Source-CongVan", "column": "Hinh thuc", "mode": "equals", "value": "Cong van"}]}',
            "# Example - Keep only one source:",
            '# "include_sources": {"daily_tasks": true, "processed": false}',
            "# Example - Add matrix block:",
            '# "matrix_blocks": [{"enabled": true, "title": "Matrix Source x Form", "row_field": "Nguon sheet", "col_field": "Hinh thuc", "value_mode": "count"}]',
            "",
            json.dumps(cfg, ensure_ascii=False, indent=2),
            "",
        ]
    )


def _normalize_report_task_config(config_payload: dict | None) -> dict:
    default_cfg = _default_report_task_config()
    baseline_profile = dict(default_cfg.get("report_profile", {}))
    baseline_source_filter = None
    baseline_download_chart = next(
        (
            dict(item)
            for item in default_cfg.get("chart_blocks", [])
            if isinstance(item, dict)
            and _normalize_text(item.get("source_column", ""))
            == _normalize_text("Download status")
        ),
        None,
    )
    if isinstance(default_cfg.get("filter_fields"), list) and default_cfg["filter_fields"]:
        baseline_source_filter = dict(default_cfg["filter_fields"][0])
    if not isinstance(config_payload, dict):
        return default_cfg

    include_sources = config_payload.get("include_sources", {})
    if isinstance(include_sources, dict):
        default_cfg["include_sources"]["daily_tasks"] = bool(
            include_sources.get("daily_tasks", default_cfg["include_sources"]["daily_tasks"])
        )
        default_cfg["include_sources"]["processed"] = bool(
            include_sources.get("processed", default_cfg["include_sources"]["processed"])
        )

    source_options = config_payload.get("source_options", {})
    if isinstance(source_options, dict):
        remove_labels = source_options.get("remove_source_labels", [])
        if isinstance(remove_labels, list):
            default_cfg["source_options"]["remove_source_labels"] = [
                _report_display_label(str(x).strip()) for x in remove_labels if str(x).strip()
            ]
        slices = source_options.get("additional_source_slices", [])
        if isinstance(slices, list):
            normalized_slices = []
            allowed_modes = {"equals", "not_equals", "contains", "in"}
            for item in slices:
                if not isinstance(item, dict):
                    continue
                label = _report_display_label(str(item.get("label", "")).strip())
                column = _report_display_label(str(item.get("column", "")).strip())
                mode = str(item.get("mode", "equals")).strip().lower()
                value = str(item.get("value", ""))
                if not label or not column:
                    continue
                if mode not in allowed_modes:
                    mode = "equals"
                normalized_slices.append(
                    {
                        "enabled": bool(item.get("enabled", True)),
                        "label": label,
                        "column": column,
                        "mode": mode,
                        "value": value,
                    }
                )
            if normalized_slices:
                default_cfg["source_options"]["additional_source_slices"] = normalized_slices

    processed_source_label = config_payload.get("processed_source_label")
    if isinstance(processed_source_label, str) and processed_source_label.strip():
        default_cfg["processed_source_label"] = _report_display_label(processed_source_label.strip())

    source_columns = config_payload.get("source_columns")
    if isinstance(source_columns, list) and source_columns:
        normalized_cols = []
        for item in source_columns:
            text = _report_display_label(str(item).strip())
            if text and text not in normalized_cols:
                normalized_cols.append(text)
        if normalized_cols:
            default_cfg["source_columns"] = normalized_cols

    extra_columns = config_payload.get("extra_source_columns")
    if isinstance(extra_columns, list):
        normalized_extra = []
        for item in extra_columns:
            text = _report_display_label(str(item).strip())
            if text and text not in normalized_extra:
                normalized_extra.append(text)
        default_cfg["extra_source_columns"] = normalized_extra

    remove_columns = config_payload.get("remove_source_columns")
    if isinstance(remove_columns, list):
        normalized_remove = []
        for item in remove_columns:
            text = _report_display_label(str(item).strip())
            if text and text not in normalized_remove:
                normalized_remove.append(text)
        default_cfg["remove_source_columns"] = normalized_remove

    filter_fields = config_payload.get("filter_fields")
    if isinstance(filter_fields, list) and filter_fields:
        normalized_filters = []
        valid_modes = {"equals_dropdown", "equals", "date_from", "date_to", "contains"}
        for item in filter_fields:
            if not isinstance(item, dict):
                continue
            label = _report_display_label(str(item.get("label", "")).strip())
            mode = str(item.get("mode", "")).strip().lower()
            source_column = _report_display_label(str(item.get("source_column", "")).strip())
            default_value = str(item.get("default", ""))
            if default_value.strip():
                default_value = _report_display_label(default_value.strip())
            if not label or mode not in valid_modes or not source_column:
                continue
            normalized_filters.append(
                {
                    "label": label,
                    "mode": mode,
                    "source_column": source_column,
                    "default": default_value,
                }
            )
        if normalized_filters:
            default_cfg["filter_fields"] = normalized_filters

    chart_visibility_defaults = config_payload.get("chart_visibility_defaults")
    if isinstance(chart_visibility_defaults, dict):
        for key in list(default_cfg["chart_visibility_defaults"].keys()):
            value = str(
                chart_visibility_defaults.get(key, default_cfg["chart_visibility_defaults"][key])
            ).upper()
            default_cfg["chart_visibility_defaults"][key] = "AN" if value == "AN" else "HIEN"

    top_limits = config_payload.get("top_limits")
    if isinstance(top_limits, dict):
        for key, default_value in default_cfg["top_limits"].items():
            try:
                value = int(top_limits.get(key, default_value))
                default_cfg["top_limits"][key] = max(1, min(value, 50))
            except Exception:
                default_cfg["top_limits"][key] = default_value

    report_profile = config_payload.get("report_profile")
    if isinstance(report_profile, dict):
        for key in ("title", "subtitle", "audience", "period_label"):
            value = str(
                report_profile.get(key, default_cfg["report_profile"].get(key, ""))
            ).strip()
            if value:
                default_cfg["report_profile"][key] = value

    report_font_family = str(
        config_payload.get("report_font_family", default_cfg.get("report_font_family", "Arial"))
    ).strip()
    if report_font_family:
        default_cfg["report_font_family"] = report_font_family

    metric_blocks = config_payload.get("metric_blocks")
    if isinstance(metric_blocks, list):
        normalized_metrics = []
        allowed_metric_types = {"total_rows", "unique_count", "count_equals", "count_nonempty"}
        for idx, item in enumerate(metric_blocks):
            if not isinstance(item, dict):
                continue
            metric_type = str(item.get("metric_type", "total_rows")).strip().lower()
            if metric_type not in allowed_metric_types:
                metric_type = "total_rows"
            label = _report_display_label(str(item.get("label", f"Metric {idx + 1}")).strip()) or f"Metric {idx + 1}"
            column = _report_display_label(str(item.get("column", "")).strip())
            value = str(item.get("value", ""))
            normalized_metrics.append(
                {
                    "enabled": bool(item.get("enabled", True)),
                    "label": label,
                    "metric_type": metric_type,
                    "column": column,
                    "value": value,
                }
            )
        if normalized_metrics:
            default_cfg["metric_blocks"] = normalized_metrics

    matrix_blocks = config_payload.get("matrix_blocks")
    if isinstance(matrix_blocks, list):
        normalized_matrix = []
        allowed_value_modes = {"count", "unique_count"}
        for idx, item in enumerate(matrix_blocks):
            if not isinstance(item, dict):
                continue
            row_field = _report_display_label(str(item.get("row_field", "")).strip())
            col_field = _report_display_label(str(item.get("col_field", "")).strip())
            if not row_field or not col_field:
                continue
            value_mode = str(item.get("value_mode", "count")).strip().lower()
            if value_mode not in allowed_value_modes:
                value_mode = "count"
            title = str(item.get("title", f"Matrix {idx + 1}")).strip() or f"Matrix {idx + 1}"
            value_column = _report_display_label(str(item.get("value_column", "")).strip())
            try:
                top_n_rows = max(1, min(int(item.get("top_n_rows", 12)), 100))
            except Exception:
                top_n_rows = 12
            try:
                top_n_cols = max(1, min(int(item.get("top_n_cols", 12)), 100))
            except Exception:
                top_n_cols = 12
            try:
                start_row = max(6, int(item.get("start_row", 72 + idx * 20)))
            except Exception:
                start_row = 72 + idx * 20
            try:
                start_col = max(1, int(item.get("start_col", 1)))
            except Exception:
                start_col = 1
            normalized_matrix.append(
                {
                    "enabled": bool(item.get("enabled", True)),
                    "title": title,
                    "row_field": row_field,
                    "col_field": col_field,
                    "value_mode": value_mode,
                    "value_column": value_column,
                    "top_n_rows": top_n_rows,
                    "top_n_cols": top_n_cols,
                    "start_row": start_row,
                    "start_col": start_col,
                }
            )
        if normalized_matrix:
            default_cfg["matrix_blocks"] = normalized_matrix

    chart_blocks = config_payload.get("chart_blocks")
    if isinstance(chart_blocks, list):
        normalized_blocks = []
        allowed_chart_types = {"bar", "column", "line", "pie", "circle"}
        allowed_modes = {"category", "month"}
        for idx, item in enumerate(chart_blocks):
            if not isinstance(item, dict):
                continue
            chart_type = str(item.get("chart_type", "bar")).strip().lower()
            mode = str(item.get("mode", "category")).strip().lower()
            source_column = _report_display_label(str(item.get("source_column", "")).strip())
            if not source_column:
                continue
            if chart_type == "circle":
                chart_type = "pie"
            if chart_type not in allowed_chart_types:
                chart_type = "bar"
            if mode not in allowed_modes:
                mode = "category"
            try:
                top_n = int(item.get("top_n", 10))
            except Exception:
                top_n = 10
            try:
                start_row = int(item.get("start_row", 6 + idx * 16))
            except Exception:
                start_row = 6 + idx * 16
            try:
                start_col = int(item.get("start_col", 6))
            except Exception:
                start_col = 6
            title = _report_display_label(str(item.get("title", f"Chart {idx + 1}")).strip()) or f"Chart {idx + 1}"
            anchor = str(item.get("anchor", f"J{start_row}")).strip() or f"J{start_row}"
            normalized_blocks.append(
                {
                    "enabled": bool(item.get("enabled", True)),
                    "title": title,
                    "chart_type": chart_type,
                    "mode": mode,
                    "source_column": source_column,
                    "top_n": max(1, min(top_n, 100)),
                    "start_row": max(6, start_row),
                    "start_col": max(1, start_col),
                    "anchor": anchor,
                }
            )
        if normalized_blocks:
            default_cfg["chart_blocks"] = normalized_blocks

    existing_filter_sources = {
        _normalize_text(item.get("source_column", ""))
        for item in default_cfg.get("filter_fields", [])
        if isinstance(item, dict)
    }
    if baseline_source_filter and _normalize_text("Nguồn sheet") not in existing_filter_sources:
        default_cfg["filter_fields"] = [baseline_source_filter] + list(default_cfg["filter_fields"])

    existing_chart_sources = {
        _normalize_text(item.get("source_column", ""))
        for item in default_cfg.get("chart_blocks", [])
        if isinstance(item, dict)
    }
    if baseline_download_chart and _normalize_text("Download status") not in existing_chart_sources:
        default_cfg["chart_blocks"] = list(default_cfg["chart_blocks"]) + [baseline_download_chart]

    legacy_title = _normalize_text(default_cfg.get("report_profile", {}).get("title", ""))
    if legacy_title == _normalize_text("Incoming Document Report"):
        default_cfg["report_profile"]["title"] = baseline_profile.get("title", "Incoming Document Report")
    legacy_subtitle = _normalize_text(default_cfg.get("report_profile", {}).get("subtitle", ""))
    if legacy_subtitle == _normalize_text(
        "Flexible template for analytics, presentation, and infographic export"
    ):
        default_cfg["report_profile"]["subtitle"] = baseline_profile.get("subtitle", "")

    base_columns = []
    for item in default_cfg["source_columns"]:
        if item not in base_columns:
            base_columns.append(item)
    for item in default_cfg["extra_source_columns"]:
        if item not in base_columns:
            base_columns.append(item)

    removable = set(default_cfg["remove_source_columns"]) - {"_Match"}
    base_columns = [col for col in base_columns if col not in removable]
    if "_Match" not in base_columns:
        base_columns.append("_Match")
    default_cfg["source_columns"] = base_columns
    return default_cfg


def _load_or_create_report_task_config(guide_path: str) -> tuple[dict, bool]:
    default_cfg = _default_report_task_config()
    guide_created = False
    try:
        if not os.path.exists(guide_path):
            Path(guide_path).parent.mkdir(parents=True, exist_ok=True)
            Path(guide_path).write_text(
                _report_task_guide_text(default_cfg),
                encoding="utf-8-sig",
            )
            guide_created = True
            return default_cfg, guide_created

        raw_text = Path(guide_path).read_text(encoding="utf-8")
        start_idx = -1
        offset = 0
        for line in raw_text.splitlines(keepends=True):
            if line.lstrip().startswith("{"):
                start_idx = offset + (len(line) - len(line.lstrip()))
                break
            offset += len(line)
        if start_idx == -1:
            start_idx = raw_text.find("{")
        end_idx = raw_text.rfind("}")
        if start_idx == -1 or end_idx == -1 or end_idx <= start_idx:
            return default_cfg, guide_created

        parsed = json.loads(raw_text[start_idx : end_idx + 1])
        return _normalize_report_task_config(parsed), guide_created
    except Exception as exc:
        logger.warning("[ReportTask] Invalid guide config %s: %s", guide_path, exc)
        return default_cfg, guide_created


def _source_structure_guide_text(
    *,
    main_excel_path: str,
    report_excel_path: str = "",
) -> str:
    payload = _load_runtime_rule_payload()
    output_layout = payload.get("output_layout", {}) if isinstance(payload, dict) else {}
    download_naming = payload.get("download_naming", {}) if isinstance(payload, dict) else {}
    excel_output = payload.get("excel_output", {}) if isinstance(payload, dict) else {}

    compact_rules = {
        "output_layout": {
            "output_root_path": output_layout.get("output_root_path", ""),
            "excel_log_folder_template": output_layout.get(
                "excel_log_folder_template", "DS ho so can xu ly"
            ),
            "download_root_folder_template": output_layout.get(
                "download_root_folder_template", "VBDEN_{YearYY}"
            ),
            "legacy_year_folder_template": output_layout.get("legacy_year_folder_template", ""),
        },
        "download_naming": {
            "folder_template": download_naming.get(
                "folder_template", "{Symbol}_{TrimmedTitle}_{SoDen}_{DayMonth}"
            ),
            "file_template": download_naming.get("file_template", "{Symbol}_{SoDen}_{DayMonth}"),
        },
        "excel_output": {
            "base_name_template": excel_output.get(
                "base_name_template", "{TodayDDMMYY}.vb den cho xu ly"
            ),
            "collision_suffix_template": excel_output.get(
                "collision_suffix_template", "_({index})"
            ),
            "discovery_glob": excel_output.get("discovery_glob", "*vb den cho xu ly*.xlsx"),
        },
    }

    lines = [
        "# SOURCE STRUCTURE GUIDE",
        "# Goal: let users customize output folder layout and naming without editing code.",
        "#",
        f"# Main Excel: {main_excel_path}",
    ]
    if report_excel_path:
        lines.append(f"# Report Excel: {report_excel_path}")
    lines.extend(
        [
            "#",
            "# Edit these keys in runtime_rules.txt:",
            "# - output_layout.excel_log_folder_template",
            "# - output_layout.download_root_folder_template",
            "# - output_layout.legacy_year_folder_template",
            "# - download_naming.folder_template",
            "# - download_naming.file_template",
            "# - excel_output.base_name_template",
            "#",
            "# Token examples: {YearYY}, {YearYYYY}, {SoDen}, {Symbol}, {TrimmedTitle}, {DayMonth}, {Agency}, {Form}",
            "# Example folder_template: {Symbol}_{TrimmedTitle}_{SoDen}_{DayMonth}",
            "# Example file_template: {Symbol}_{SoDen}_{DayMonth}",
            '# Do not use Windows-invalid characters in names: < > : " / \\ | ? *',
            "",
            json.dumps(compact_rules, ensure_ascii=False, indent=2),
            "",
        ]
    )
    return "\n".join(lines)


def _write_source_structure_guide(
    guide_path: str,
    *,
    main_excel_path: str,
    report_excel_path: str = "",
) -> str:
    Path(guide_path).parent.mkdir(parents=True, exist_ok=True)
    Path(guide_path).write_text(
        _source_structure_guide_text(
            main_excel_path=main_excel_path,
            report_excel_path=report_excel_path,
        ),
        encoding="utf-8-sig",
    )
    return guide_path


def _global_report_template_text(
    *,
    report_excel_path: str,
    report_guide_path: str,
) -> str:
    preset = _default_report_task_config()
    return "\n".join(
        [
            "# GLOBAL REPORT TEMPLATE (Basel + World Bank reference)",
            f"# Report Excel: {report_excel_path}",
            f"# Report Guide: {report_guide_path}",
            "#",
            "# 1) Basel-inspired structure",
            "# - At-a-glance key metrics",
            "# - Standardized tables/charts for comparability",
            "# - Consistent filter taxonomy for repeatable disclosures",
            "# - Data assurance traceability (source + naming + versioned guide)",
            "#",
            "# 2) World Bank-inspired results structure",
            "# - Results chain: input/process/output/outcome",
            "# - Indicator fields should keep baseline/target/current when needed",
            "# - Explicit reporting frequency and source definition",
            "# - Keep implementation/progress view separately filterable",
            "#",
            "# 3) Recommended config preset for this tool",
            "# - Keep include_sources flexible",
            "# - Use metric_blocks for standard KPI deck",
            "# - Use chart_blocks for 1/all chart mode",
            "",
            json.dumps(preset, ensure_ascii=False, indent=2),
            "",
            "# 4) Authoritative references",
            "# Basel: https://www.bis.org/fsi/fsisummaries/pillar3_framework.htm",
            "# Basel machine-readable disclosure: https://www.bis.org/bcbs/publ/d604.htm",
            "# World Bank results overview: https://projects.worldbank.org/en/results",
            "# World Bank project cycle (ISR/ICR): https://projects.worldbank.org/en/projects-operations/products-and-services/brief/projectcycle.print",
            "# World Bank measuring/reporting results factsheet: https://thedocs.worldbank.org/en/doc/993981558646869961-0290022019/original/MeasuringResultsFactSheets2019.pdf",
            "",
        ]
    )


def _write_global_report_template(
    template_path: str,
    *,
    report_excel_path: str,
    report_guide_path: str,
) -> str:
    Path(template_path).parent.mkdir(parents=True, exist_ok=True)
    Path(template_path).write_text(
        _global_report_template_text(
            report_excel_path=report_excel_path,
            report_guide_path=report_guide_path,
        ),
        encoding="utf-8-sig",
    )
    return template_path


def _report_customization_guide_text(report_guide_path: str) -> str:
    return "\n".join(
        [
            "# REPORT TEMPLATE CUSTOMIZATION GUIDE",
            f"# Edit file: {report_guide_path}",
            "#",
            "# A) Add/Delete source",
            '# 1) include_sources: {"daily_tasks": true, "processed": false}',
            '# 2) remove source label: "source_options": {"remove_source_labels": ["VB da xu ly"]}',
            '# 3) add derived source slice: {"enabled": true, "label": "Source-CongVan", "column": "Hinh thuc", "mode": "equals", "value": "Cong van"}',
            "#    mode: equals | not_equals | contains | in   (for mode=in, split values by '|')",
            "#",
            "# B) Add/Delete metric",
            "# metric_type: total_rows | unique_count | count_equals | count_nonempty",
            '# example: {"enabled": true, "label":"Downloaded", "metric_type":"count_equals", "column":"Download status", "value":"Da tai"}',
            "#",
            "# C) Add/Delete filter row",
            "# filter mode: equals_dropdown | equals | date_from | date_to | contains",
            '# example: {"label":"Agency","mode":"equals_dropdown","source_column":"co quan ban hanh","default":"Tat ca"}',
            "#",
            "# D) Matrix block",
            "# matrix = cross-tab by row_field x col_field",
            '# example: {"enabled":true,"title":"Matrix Source x Form","row_field":"Nguon sheet","col_field":"Hinh thuc","value_mode":"count"}',
            "#",
            "# E) Chart block",
            "# chart_type: bar | column | line | pie | circle (circle uses pie)",
            '# example: {"enabled":true,"title":"By Agency","chart_type":"bar","mode":"category","source_column":"co quan ban hanh","top_n":10,"anchor":"J6"}',
            "#",
            "# F) Presentation profile / font",
            '# report_profile: {"title":"Incoming Document Report","subtitle":"Ops dashboard","audience":"Leadership","period_label":"Monthly"}',
            '# report_font_family: "Arial"  (or "Segoe UI", "Tahoma")',
            "",
        ]
    )


def _write_report_customization_guide(path: str, report_guide_path: str) -> str:
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    Path(path).write_text(_report_customization_guide_text(report_guide_path), encoding="utf-8-sig")
    return path


def _report_infographic_json_text(summary: dict) -> str:
    return json.dumps(summary, ensure_ascii=False, indent=2)


def _report_presentation_outline_text(summary: dict) -> str:
    profile = summary.get("profile", {})
    metrics = summary.get("metrics", [])
    charts = summary.get("charts", [])
    sources = summary.get("sources", [])
    readiness = summary.get("readiness", "")
    exceptions = summary.get("exceptions", [])
    lines = [
        f"# {profile.get('title', 'Report Template')}",
        "",
        f"- Reporting scope: {', '.join(sources) if sources else 'N/A'}",
        f"- Generated at: {summary.get('generated_at', '')}",
        f"- Readiness: {readiness or 'N/A'}",
        "",
        "## 1. Executive Summary",
    ]
    for metric in metrics[:6]:
        lines.append(f"- {metric.get('label', 'Metric')}: {metric.get('value', 0)}")
    lines.extend(
        [
            "",
            "## 2. Operational Trend Highlights",
        ]
    )
    for chart in charts:
        lines.append(
            f"- {chart.get('title', 'Chart')} ({chart.get('chart_type', '')}, {chart.get('mode', '')})"
        )
    lines.extend(
        [
            "",
            "## 3. Risk / Bottleneck Signals",
        ]
    )
    if exceptions:
        for item in exceptions[:5]:
            lines.append(
                f"- [{item.get('level', 'Info')}] {item.get('issue', 'Issue')}: {item.get('count', 0)}"
            )
    else:
        lines.append("- No material exception captured in the current summary.")
    lines.extend(
        [
            "",
            "## 4. Action Plan",
            "- Confirm owner for each top recurring category.",
            "- Set next reporting checkpoint with the same template for comparability.",
            "",
        ]
    )
    return "\n".join(lines)


def _report_infographic_svg_text(summary: dict) -> str:
    metrics = summary.get("metrics", [])[:4]
    charts = summary.get("charts", [])[:2]
    readiness = str(summary.get("readiness", "N/A"))
    exceptions = summary.get("exceptions", [])[:3]
    width = 1400
    height = 900
    card_w = 310
    card_h = 120
    pad = 24
    title = str(summary.get("profile", {}).get("title", "REPORT TEMPLATE"))
    subtitle = str(summary.get("profile", {}).get("subtitle", "Template infographic export"))
    svg_lines = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" viewBox="0 0 {width} {height}">',
        '<rect x="0" y="0" width="100%" height="100%" fill="#F5F8FA"/>',
        f'<text x="{pad}" y="44" font-family="Segoe UI, Arial" font-size="30" font-weight="700" fill="#14324A">{title}</text>',
        f'<text x="{pad}" y="76" font-family="Segoe UI, Arial" font-size="16" fill="#4B6172">{subtitle}</text>',
        f'<text x="{pad}" y="100" font-family="Segoe UI, Arial" font-size="15" fill="#8A3B12">Readiness: {readiness}</text>',
    ]
    for i, metric in enumerate(metrics):
        x = pad + i * (card_w + 16)
        y = 110
        label = str(metric.get("label", "Metric"))
        value = str(metric.get("value", 0))
        svg_lines.extend(
            [
                f'<rect x="{x}" y="{y}" width="{card_w}" height="{card_h}" rx="8" fill="#FFFFFF" stroke="#D8E1E8"/>',
                f'<text x="{x + 16}" y="{y + 40}" font-family="Segoe UI, Arial" font-size="15" fill="#61788A">{label}</text>',
                f'<text x="{x + 16}" y="{y + 86}" font-family="Segoe UI, Arial" font-size="34" font-weight="700" fill="#14324A">{value}</text>',
            ]
        )
    base_y = 280
    for idx, chart in enumerate(charts):
        x0 = pad + idx * 680
        y0 = base_y
        svg_lines.append(
            f'<rect x="{x0}" y="{y0}" width="650" height="560" rx="8" fill="#FFFFFF" stroke="#D8E1E8"/>'
        )
        svg_lines.append(
            f'<text x="{x0 + 16}" y="{y0 + 32}" font-family="Segoe UI, Arial" font-size="18" font-weight="700" fill="#14324A">{chart.get("title","Chart")}</text>'
        )
        labels = chart.get("labels", [])[:8]
        values = chart.get("values", [])[:8]
        max_v = max(values) if values else 1
        for r, (lbl, val) in enumerate(zip(labels, values)):
            bar_x = x0 + 180
            bar_y = y0 + 70 + r * 55
            bar_w = int((430 * val / max_v)) if max_v else 0
            svg_lines.append(
                f'<text x="{x0 + 16}" y="{bar_y + 20}" font-family="Segoe UI, Arial" font-size="13" fill="#4B6172">{str(lbl)[:20]}</text>'
            )
            svg_lines.append(
                f'<rect x="{bar_x}" y="{bar_y}" width="{bar_w}" height="22" fill="#3E7CB1"/>'
            )
            svg_lines.append(
                f'<text x="{bar_x + bar_w + 8}" y="{bar_y + 17}" font-family="Segoe UI, Arial" font-size="12" fill="#14324A">{val}</text>'
            )
    if exceptions:
        box_y = 842
        svg_lines.append(
            f'<rect x="{pad}" y="{box_y - 26}" width="1352" height="42" rx="8" fill="#FFF4E5" stroke="#F0C36D"/>'
        )
        summary_text = " | ".join(
            [
                f"{item.get('level', 'Info')}: {item.get('issue', '')} ({item.get('count', 0)})"
                for item in exceptions
            ]
        )
        svg_lines.append(
            f'<text x="{pad + 14}" y="{box_y}" font-family="Segoe UI, Arial" font-size="13" fill="#7A4E00">{summary_text[:180]}</text>'
        )
    svg_lines.append("</svg>")
    return "\n".join(svg_lines)


def _write_report_story_pack(
    report_dir: str,
    base_name: str,
    summary: dict,
) -> tuple[str, str, str]:
    json_path = os.path.join(report_dir, f"{base_name}_infographic.json")
    md_path = os.path.join(report_dir, f"{base_name}_presentation_outline.md")
    svg_path = os.path.join(report_dir, f"{base_name}_infographic.svg")
    Path(json_path).write_text(_report_infographic_json_text(summary), encoding="utf-8-sig")
    Path(md_path).write_text(_report_presentation_outline_text(summary), encoding="utf-8-sig")
    Path(svg_path).write_text(_report_infographic_svg_text(summary), encoding="utf-8")
    return json_path, md_path, svg_path


def _build_report_task_sheet_configurable(
    wb,
    df_active: pd.DataFrame,
    df_processed: pd.DataFrame,
    report_config: dict | None = None,
) -> dict:
    report_name = "Report task"
    settings = _normalize_report_task_config(report_config)

    if report_name in wb.sheetnames:
        ws_existing = wb[report_name]
        wb.remove(ws_existing)
    ws = wb.create_sheet(report_name, 0)

    from openpyxl.chart import BarChart, LineChart, PieChart, Reference
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.worksheet.table import Table, TableStyleInfo

    def text_value(value: object) -> str:
        return _clean_cell_text(value)

    def to_date(value: object):
        text = text_value(value)
        if not text:
            return None
        parsed = pd.to_datetime(text, errors="coerce", dayfirst=True)
        if pd.isna(parsed):
            return text
        return parsed.to_pydatetime()

    def parse_date_series(values: pd.Series) -> pd.Series:
        if values is None:
            return pd.Series(dtype="datetime64[ns]")
        normalized = values.fillna("").map(text_value)
        trimmed = normalized.map(
            lambda value: value.split("|", 1)[0].strip() if "|" in value else value.strip()
        )
        return pd.to_datetime(trimmed, errors="coerce", dayfirst=True)

    def extract_local_path(value: object) -> str:
        text = text_value(value)
        if not text:
            return ""
        match = re.search(r'HYPERLINK\("([^"]+)"', text, re.IGNORECASE)
        if match:
            text = match.group(1)
        text = text.strip().strip('"')
        if text.lower().startswith("file:///"):
            text = text[8:]
        if re.match(r"^[A-Za-z]:[\\/]", text) or text.startswith("\\\\"):
            return os.path.abspath(os.path.expanduser(os.path.expandvars(text)))
        return ""

    def detect_download_status(row: pd.Series) -> str:
        status = text_value(row.get("status", ""))
        trace = text_value(row.get("tracelog", row.get("Tracelog", "")))
        visible_download = text_value(row.get("file download", ""))
        path = extract_local_path(row.get("download_path", row.get("file download", "")))
        blob = " ".join([status, trace, visible_download, path]).lower()
        normalized = unicodedata.normalize("NFKD", blob)
        normalized = "".join(ch for ch in normalized if not unicodedata.combining(ch))
        file_exists = bool(path and os.path.exists(path))
        if file_exists:
            return "Da tai"
        if any(
            term in normalized
            for term in (
                "missing physical file",
                "thieu file",
                "khong tim thay file",
                "file missing",
                "no such file",
                "not found",
            )
        ):
            return "Thieu file"
        if any(
            term in normalized for term in ("error", "loi", "failed", "that bai", "quarantine")
        ):
            return "Loi"
        if any(term in normalized for term in ("skip", "bo qua", "excluded")):
            return "Bo qua"
        if any(term in normalized for term in ("success", "download ok", "tai ok", "downloaded")):
            return "Thieu file"
        if path or "hyperlink(" in normalized:
            return "Thieu file"
        return "Chua ro"

    active = df_active.copy() if df_active is not None else pd.DataFrame()
    processed = df_processed.copy() if df_processed is not None else pd.DataFrame()
    include_sources = settings.get("include_sources", {})
    frames: list[pd.DataFrame] = []
    if bool(include_sources.get("daily_tasks", True)) and not active.empty:
        active["NguÃ¡Â»â€œn sheet"] = "Daily_Tasks"
        frames.append(active)
    if bool(include_sources.get("processed", True)) and not processed.empty:
        processed_label = settings.get("processed_source_label", "VB da xu ly")
        processed["NguÃ¡Â»â€œn sheet"] = processed_label
        frames.append(processed)
    report_df = pd.concat(frames, ignore_index=True, sort=False) if frames else pd.DataFrame()
    source_options = settings.get("source_options", {})
    if isinstance(source_options, dict) and not report_df.empty:
        normalized_col_map = {_normalize_text(col): col for col in report_df.columns}

        def _resolve_df_col(name: object) -> str:
            raw = str(name or "").strip()
            if raw in report_df.columns:
                return raw
            return normalized_col_map.get(_normalize_text(raw), raw)

        remove_labels = source_options.get("remove_source_labels", [])
        if isinstance(remove_labels, list):
            remove_set = {str(x).strip() for x in remove_labels if str(x).strip()}
            if remove_set and "NguÃƒÂ¡Ã‚Â»Ã¢â‚¬Å“n sheet" in report_df.columns:
                report_df = report_df[
                    ~report_df["NguÃƒÂ¡Ã‚Â»Ã¢â‚¬Å“n sheet"].astype(str).isin(remove_set)
                ].copy()

        # Robust source-label cleanup even when legacy mojibake keys are present.
        if isinstance(remove_labels, list):
            remove_set = {str(x).strip() for x in remove_labels if str(x).strip()}
            source_name_col = next(
                (
                    col
                    for col in report_df.columns
                    if _normalize_text(col) == _normalize_text("Nguá»“n sheet")
                ),
                "",
            )
            if remove_set and source_name_col:
                report_df = report_df[
                    ~report_df[source_name_col].astype(str).isin(remove_set)
                ].copy()

        additional_slices = source_options.get("additional_source_slices", [])
        extra_frames: list[pd.DataFrame] = []
        if isinstance(additional_slices, list):
            for slice_cfg in additional_slices:
                if not isinstance(slice_cfg, dict) or not bool(slice_cfg.get("enabled", True)):
                    continue
                label = str(slice_cfg.get("label", "")).strip()
                column = _resolve_df_col(slice_cfg.get("column", ""))
                mode = str(slice_cfg.get("mode", "equals")).strip().lower()
                value = str(slice_cfg.get("value", ""))
                if not label or column not in report_df.columns:
                    continue
                series = report_df[column].fillna("").astype(str)
                if mode == "contains":
                    mask = (
                        series.str.contains(value, case=False, na=False)
                        if value
                        else series.str.len() > 0
                    )
                elif mode == "not_equals":
                    mask = series != value
                elif mode == "in":
                    tokens = [t.strip() for t in value.split("|") if t.strip()]
                    mask = series.isin(tokens) if tokens else series.str.len() > 0
                else:
                    mask = series == value
                sliced = report_df[mask].copy()
                if sliced.empty:
                    continue
                sliced["NguÃƒÂ¡Ã‚Â»Ã¢â‚¬Å“n sheet"] = label
                extra_frames.append(sliced)
        if extra_frames:
            report_df = pd.concat([report_df] + extra_frames, ignore_index=True, sort=False)
        source_name_variants = [
            col
            for col in report_df.columns
            if _normalize_text(col) == _normalize_text("Nguá»“n sheet")
        ]
        if source_name_variants:
            if "Nguá»“n sheet" not in report_df.columns:
                report_df = report_df.rename(columns={source_name_variants[0]: "Nguá»“n sheet"})
                source_name_variants = [
                    col
                    for col in report_df.columns
                    if _normalize_text(col) == _normalize_text("Nguá»“n sheet")
                ]
            for variant in source_name_variants:
                if variant == "Nguá»“n sheet":
                    continue
                report_df["Nguá»“n sheet"] = report_df["Nguá»“n sheet"].where(
                    report_df["Nguá»“n sheet"].astype(str).str.strip() != "",
                    report_df[variant].astype(str),
                )
                report_df = report_df.drop(columns=[variant], errors="ignore")
    if "Download status" not in report_df.columns:
        report_df["Download status"] = (
            report_df.apply(detect_download_status, axis=1) if not report_df.empty else []
        )

    source_columns = [_report_display_label(col) for col in list(settings.get("source_columns", []))]
    source_columns = [str(col).strip() for col in source_columns if str(col).strip()]
    # Keep order while removing duplicates to avoid malformed table headers.
    source_columns = list(dict.fromkeys(source_columns))
    if "_Match" not in source_columns:
        source_columns.append("_Match")

    if not report_df.empty:
        source_df = report_df.copy()
    else:
        source_df = pd.DataFrame()
    # Canonicalize common column labels for stable display and matching.
    if not source_df.empty:
        rename_map = {}
        for raw_col in source_df.columns:
            clean_col = _report_display_label(raw_col)
            if clean_col and clean_col != raw_col:
                rename_map[raw_col] = clean_col
        if rename_map:
            source_df = source_df.rename(columns=rename_map)
        source_df = _collapse_report_duplicate_columns(source_df)
    raw_source_df = source_df.copy()
    raw_source_row_count = int(len(raw_source_df))
    duplicate_removed_count = 0

    def _frame_text_series(frame: pd.DataFrame, column_name: str) -> pd.Series:
        if frame is None or frame.empty:
            return pd.Series(dtype="object")
        if not column_name or column_name not in frame.columns:
            return pd.Series(["" for _ in range(len(frame))], index=frame.index, dtype="object")
        return frame[column_name].fillna("").map(text_value)

    if not source_df.empty:
        source_norm_map = {_normalize_text(col): col for col in source_df.columns}
        source_name_raw_col = source_norm_map.get(_normalize_text("Nguồn sheet"), "Nguồn sheet")
        so_den_raw_col = source_norm_map.get(_normalize_text("Số đến"), "Số đến")
        ky_hieu_raw_col = source_norm_map.get(_normalize_text("ký hiệu"), "ký hiệu")
        agency_raw_col = source_norm_map.get(_normalize_text("cơ quan ban hành"), "cơ quan ban hành")
        received_raw_col = source_norm_map.get(_normalize_text("ngày đến"), "ngày đến")
        deadline_raw_col = source_norm_map.get(_normalize_text("hạn xử lý"), "hạn xử lý")
        summary_raw_col = source_norm_map.get(_normalize_text("trích yếu"), "trích yếu")
        form_raw_col = source_norm_map.get(_normalize_text("Hình thức"), "Hình thức")
        raw_status_col = source_norm_map.get(_normalize_text("status"), "status")
        raw_source_df["_report_row_ordinal"] = range(len(raw_source_df))
        so_den_norm = _frame_text_series(raw_source_df, so_den_raw_col).map(_normalize_text)
        ky_hieu_norm = _frame_text_series(raw_source_df, ky_hieu_raw_col).map(_normalize_text)
        agency_norm = _frame_text_series(raw_source_df, agency_raw_col).map(_normalize_text)
        received_norm = _frame_text_series(raw_source_df, received_raw_col).map(_normalize_text)
        deadline_norm = _frame_text_series(raw_source_df, deadline_raw_col).map(_normalize_text)
        summary_norm = _frame_text_series(raw_source_df, summary_raw_col).map(_normalize_text)
        form_norm = _frame_text_series(raw_source_df, form_raw_col).map(_normalize_text)
        source_norm = _frame_text_series(raw_source_df, source_name_raw_col).map(_normalize_text)
        download_status_norm = _frame_text_series(raw_source_df, "Download status").map(_normalize_text)
        status_norm = _frame_text_series(raw_source_df, raw_status_col).map(_normalize_text)

        primary_key = (so_den_norm + "|" + ky_hieu_norm).where(
            (so_den_norm != "") | (ky_hieu_norm != ""),
            "",
        )
        primary_agency_df = pd.DataFrame(
            {
                "primary_key": primary_key,
                "agency_norm": agency_norm,
            }
        )
        primary_agency_df = primary_agency_df[
            (primary_agency_df["primary_key"] != "") & (primary_agency_df["agency_norm"] != "")
        ]
        primary_agency_counts = (
            primary_agency_df.groupby("primary_key")["agency_norm"].nunique().to_dict()
            if not primary_agency_df.empty
            else {}
        )
        needs_agency_fallback = primary_key.map(
            lambda value: bool(value and primary_agency_counts.get(value, 0) > 1)
        )
        identity_key = primary_key.where(
            ~needs_agency_fallback,
            primary_key + "|" + agency_norm,
        )
        business_key = (
            so_den_norm
            + "|"
            + ky_hieu_norm
            + "|"
            + agency_norm
            + "|"
            + received_norm
            + "|"
            + deadline_norm
            + "|"
            + summary_norm
            + "|"
            + form_norm
        )
        has_business_signal = (
            (so_den_norm != "")
            | (ky_hieu_norm != "")
            | (agency_norm != "")
            | (received_norm != "")
            | (deadline_norm != "")
            | (summary_norm != "")
            | (form_norm != "")
        )
        business_key = business_key.where(has_business_signal, identity_key)
        fallback_row_keys = raw_source_df["_report_row_ordinal"].map(lambda value: f"row-{value}")
        business_key = business_key.where(business_key != "", fallback_row_keys)
        completeness_score = (
            (so_den_norm != "").astype(int)
            + (ky_hieu_norm != "").astype(int)
            + (agency_norm != "").astype(int)
            + (received_norm != "").astype(int)
            + (deadline_norm != "").astype(int)
            + (summary_norm != "").astype(int)
            + (form_norm != "").astype(int)
        )
        download_rank = download_status_norm.map(
            {
                _normalize_text("Da tai"): 4,
                _normalize_text("Chua ro"): 3,
                _normalize_text("Bo qua"): 2,
                _normalize_text("Thieu file"): 1,
                _normalize_text("Loi"): 0,
            }
        ).fillna(0)
        status_rank = status_norm.map(
            {
                _normalize_text("Success"): 4,
                _normalize_text("Skipped (Existing artifact detected)"): 3,
                _normalize_text("Pending"): 2,
                _normalize_text("Missing physical file"): 1,
                _normalize_text("Failed"): 0,
            }
        ).fillna(0)
        source_rank = source_norm.map(
            {
                _normalize_text("Daily_Tasks"): 2,
                _normalize_text(_report_display_label(settings.get("processed_source_label", "VB đã xử lý"))): 1,
            }
        ).fillna(0)
        raw_source_df["_report_identity_key"] = identity_key
        raw_source_df["_report_business_key"] = business_key
        raw_source_df["_report_completeness"] = completeness_score
        raw_source_df["_report_download_rank"] = download_rank
        raw_source_df["_report_status_rank"] = status_rank
        raw_source_df["_report_source_rank"] = source_rank
        grouped_source_trace = (
            raw_source_df.groupby("_report_business_key")[source_name_raw_col]
            .apply(
                lambda series: " + ".join(
                    dict.fromkeys(
                        text_value(value) for value in series.tolist() if text_value(value)
                    )
                )
            )
            .to_dict()
        )
        grouped_raw_counts = raw_source_df["_report_business_key"].value_counts().to_dict()
        source_df = (
            raw_source_df.sort_values(
                by=[
                    "_report_business_key",
                    "_report_completeness",
                    "_report_download_rank",
                    "_report_status_rank",
                    "_report_source_rank",
                    "_report_row_ordinal",
                ],
                ascending=[True, False, False, False, False, True],
                kind="stable",
            )
            .drop_duplicates(subset=["_report_business_key"], keep="first")
            .sort_values(by="_report_row_ordinal", kind="stable")
            .copy()
        )
        source_df["_report_source_trace"] = source_df["_report_business_key"].map(grouped_source_trace)
        source_df["_report_raw_group_rows"] = (
            source_df["_report_business_key"].map(grouped_raw_counts).fillna(1).astype(int)
        )
        duplicate_removed_count = max(0, raw_source_row_count - int(len(source_df)))
    source_df["NÃ„Æ’m ngÃƒÂ y Ã„â€˜Ã¡ÂºÂ¿n"] = (
        parse_date_series(source_df.get("ngÃƒÂ y Ã„â€˜Ã¡ÂºÂ¿n", pd.Series(dtype="object")))
        .dt.year.fillna("")
        .astype(str)
    )
    source_df["NÃ„Æ’m hÃ¡ÂºÂ¡n xÃ¡Â»Â­ lÃƒÂ½"] = (
        parse_date_series(source_df.get("hÃ¡ÂºÂ¡n xÃ¡Â»Â­ lÃƒÂ½", pd.Series(dtype="object")))
        .dt.year.fillna("")
        .astype(str)
    )
    source_norm_map = {_normalize_text(col): col for col in source_df.columns}
    received_col = source_norm_map.get(_normalize_text("ngÃ y Ä‘áº¿n"), "ngÃ y Ä‘áº¿n")
    deadline_col = source_norm_map.get(_normalize_text("háº¡n xá»­ lÃ½"), "háº¡n xá»­ lÃ½")
    source_df["NÄƒm ngÃ y Ä‘áº¿n"] = (
        parse_date_series(source_df.get(received_col, pd.Series(dtype="object")))
        .dt.year.fillna("")
        .astype(str)
    )
    source_df["NÄƒm háº¡n xá»­ lÃ½"] = (
        parse_date_series(source_df.get(deadline_col, pd.Series(dtype="object")))
        .dt.year.fillna("")
        .astype(str)
    )
    source_df["_Match"] = ""
    source_df = source_df.reindex(columns=source_columns, fill_value="")

    source_rows: list[list[object]] = []
    for _, row in source_df.iterrows():
        row_values = []
        for col in source_columns:
            if _normalize_text(col) in {"ngayden", "hanxuly"}:
                row_values.append(to_date(row.get(col, "")))
            else:
                row_values.append(text_value(row.get(col, "")))
        source_rows.append(row_values)
    if not source_rows:
        source_rows = [["" for _ in source_columns]]

    color_rules = _excel_color_rules()
    title_fill = PatternFill(
        "solid", fgColor=_safe_hex_color(color_rules.get("report_title_fill"), "0F2533")
    )
    header_fill = PatternFill(
        "solid", fgColor=_safe_hex_color(color_rules.get("report_header_fill"), "1B3A4B")
    )
    filter_fill = PatternFill(
        "solid", fgColor=_safe_hex_color(color_rules.get("report_filter_fill"), "E2F0D9")
    )
    border_color = _safe_hex_color(color_rules.get("report_border"), "D9D9D9")
    border = Border(
        left=Side(style="thin", color=border_color),
        right=Side(style="thin", color=border_color),
        top=Side(style="thin", color=border_color),
        bottom=Side(style="thin", color=border_color),
    )
    report_font_name = str(settings.get("report_font_family", "Arial")).strip() or "Arial"
    title_font = Font(
        name=report_font_name,
        size=14,
        bold=True,
        color=_safe_hex_color(color_rules.get("report_title_font"), "FFFFFF"),
    )
    header_font = Font(
        name=report_font_name,
        size=10,
        bold=True,
        color=_safe_hex_color(color_rules.get("report_header_font"), "FFFFFF"),
    )
    data_font = Font(
        name=report_font_name,
        size=10,
        color=_safe_hex_color(color_rules.get("report_data_font"), "1F1F1F"),
    )
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    wrap = Alignment(vertical="top", wrap_text=True)
    profile = settings.get("report_profile", {})
    report_title = str(profile.get("title", "REPORT TASK")).strip() or "REPORT TASK"
    report_subtitle = str(profile.get("subtitle", "")).strip()

    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:H1")
    ws["A1"] = report_title
    ws["A1"].font = title_font
    ws["A1"].fill = title_fill
    ws["A1"].alignment = center
    ws["A2"] = "Updated / Cập nhật"
    ws["B2"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws["D2"] = "Sources / Nguồn"
    src_names = []
    if bool(include_sources.get("daily_tasks", True)):
        src_names.append("Daily_Tasks")
    if bool(include_sources.get("processed", True)):
        src_names.append(_report_display_label(settings.get("processed_source_label", "VB Ä‘Ã£ xá»­ lÃ½")))
    ws["E2"] = " + ".join(src_names) if src_names else "None"
    if report_subtitle:
        ws["D3"] = report_subtitle
        ws["D3"].font = data_font
    ws["A3"] = "Total docs"
    ws["B3"] = len(source_df)

    filter_defs = settings.get("filter_fields", [])
    if not isinstance(filter_defs, list):
        filter_defs = []
    if not filter_defs:
        filter_defs = _default_report_task_config().get("filter_fields", [])

    ws["A5"] = "Filter / Bộ lọc"
    ws["B5"] = "Value / Giá trị"
    for cell in ("A5", "B5"):
        ws[cell].fill = header_fill
        ws[cell].font = header_font
        ws[cell].alignment = center
        ws[cell].border = border

    source_col_index = {name: idx for idx, name in enumerate(source_columns)}
    normalized_source_name_map = {_normalize_text(name): name for name in source_columns}

    def _resolve_source_column_name(name: object) -> str:
        raw = str(name or "").strip()
        if raw in source_col_index:
            return raw
        normalized = _normalize_text(raw)
        direct = normalized_source_name_map.get(normalized)
        if direct:
            return direct
        if normalized:
            best_name = ""
            best_score = 0.0
            for nkey, original in normalized_source_name_map.items():
                score = difflib.SequenceMatcher(a=normalized, b=nkey).ratio()
                if score > best_score:
                    best_score = score
                    best_name = original
            if best_name and best_score >= 0.45:
                return best_name
        return raw

    metric_blocks = settings.get("metric_blocks", [])
    if not isinstance(metric_blocks, list) or not metric_blocks:
        metric_blocks = _default_report_task_config().get("metric_blocks", [])
    rendered_metrics: list[dict] = []

    def _metric_value(metric_cfg: dict) -> int:
        metric_type = str(metric_cfg.get("metric_type", "total_rows")).strip().lower()
        col_name = _resolve_source_column_name(metric_cfg.get("column", ""))
        if metric_type == "total_rows":
            return int(len(source_df))
        if col_name not in source_df.columns:
            return 0
        series = source_df[col_name].fillna("").map(text_value)
        if metric_type == "unique_count":
            return int(series[series != ""].nunique())
        if metric_type == "count_nonempty":
            return int((series != "").sum())
        if metric_type == "count_equals":
            target = text_value(metric_cfg.get("value", ""))
            return int((series == target).sum()) if target else 0
        return int(len(source_df))

    metric_row = 3
    for metric in metric_blocks:
        if not isinstance(metric, dict) or not bool(metric.get("enabled", True)):
            continue
        label = str(metric.get("label", "Metric")).strip() or "Metric"
        metric_val = _metric_value(metric)
        ws.cell(metric_row, 1).value = _report_display_label(label)
        ws.cell(metric_row, 1).font = header_font
        ws.cell(metric_row, 1).fill = header_fill
        ws.cell(metric_row, 1).alignment = center
        ws.cell(metric_row, 1).border = border
        ws.cell(metric_row, 2).value = metric_val
        ws.cell(metric_row, 2).font = data_font
        ws.cell(metric_row, 2).alignment = center
        ws.cell(metric_row, 2).border = border
        rendered_metrics.append(
            {
                "label": label,
                "value": int(metric_val),
                "metric_type": str(metric.get("metric_type", "total_rows")),
                "column": _resolve_source_column_name(metric.get("column", "")),
            }
        )
        metric_row += 1

    def _text_series(column_name: str) -> pd.Series:
        if not column_name or column_name not in source_df.columns:
            return pd.Series(["" for _ in range(len(source_df))], index=source_df.index, dtype="object")
        return source_df[column_name].fillna("").map(text_value)

    def _nonempty_count(column_name: str) -> int:
        series = _text_series(column_name)
        return int((series != "").sum())

    def _ratio_text(value: int, total: int) -> str:
        if total <= 0:
            return "0.0%"
        return f"{(value / total) * 100:.1f}%"

    def _write_section_title(row_idx: int, title: str) -> None:
        ws.merge_cells(f"A{row_idx}:E{row_idx}")
        cell = ws.cell(row_idx, 1)
        cell.value = title
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border

    def _style_header_row(row_idx: int, start_col: int, end_col: int) -> None:
        for col_idx in range(start_col, end_col + 1):
            cell = ws.cell(row_idx, col_idx)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center
            cell.border = border

    def _style_data_row(row_idx: int, start_col: int, end_col: int, center_cols: set[int] | None = None) -> None:
        center_cols = center_cols or set()
        for col_idx in range(start_col, end_col + 1):
            cell = ws.cell(row_idx, col_idx)
            cell.font = data_font
            cell.border = border
            cell.alignment = center if col_idx in center_cols else wrap

    total_docs = int(len(source_df))
    raw_total_docs = int(raw_source_row_count)
    source_name_col = _resolve_source_column_name("Nguồn sheet")
    agency_col_name = _resolve_source_column_name("Cơ quan ban hành")
    form_col_name = _resolve_source_column_name("Hình thức")
    received_col_name = _resolve_source_column_name("ngày đến")
    deadline_col_name = _resolve_source_column_name("hạn xử lý")
    summary_col_name = _resolve_source_column_name("Trích yếu")
    so_den_col_name = _resolve_source_column_name("Số đến")
    ky_hieu_col_name = _resolve_source_column_name("Ký hiệu")
    download_status_col_name = _resolve_source_column_name("Download status")

    identity_columns = [so_den_col_name, ky_hieu_col_name, agency_col_name, received_col_name]
    identity_mask = pd.Series(True, index=source_df.index, dtype=bool)
    for col_name in identity_columns:
        identity_mask = identity_mask & (_text_series(col_name) != "")
    complete_identity_count = int(identity_mask.sum()) if total_docs else 0
    missing_identity_count = max(0, total_docs - complete_identity_count)

    deadline_nonempty_count = _nonempty_count(deadline_col_name)
    summary_nonempty_count = _nonempty_count(summary_col_name)
    agency_nonempty_count = _nonempty_count(agency_col_name)
    form_nonempty_count = _nonempty_count(form_col_name)
    received_nonempty_count = _nonempty_count(received_col_name)
    so_den_nonempty_count = _nonempty_count(so_den_col_name)
    ky_hieu_nonempty_count = _nonempty_count(ky_hieu_col_name)

    download_status_series = _text_series(download_status_col_name)
    download_success_count = int((download_status_series == "Da tai").sum())
    download_missing_count = int((download_status_series == "Thieu file").sum())
    download_error_count = int((download_status_series == "Loi").sum())
    download_skip_count = int((download_status_series == "Bo qua").sum())
    download_unknown_count = int(
        total_docs
        - download_success_count
        - download_missing_count
        - download_error_count
        - download_skip_count
    )

    completeness_ratio = (complete_identity_count / total_docs) if total_docs else 0.0
    unavailable_ratio = (
        (download_missing_count + download_error_count) / total_docs if total_docs else 0.0
    )
    if completeness_ratio >= 0.85 and unavailable_ratio <= 0.10:
        readiness_label = "Good / Tốt"
    elif completeness_ratio >= 0.55 and unavailable_ratio <= 0.35:
        readiness_label = "Watch / Theo dõi"
    else:
        readiness_label = "At risk / Rủi ro"

    raw_source_name_col = next(
        (
            col_name
            for col_name in raw_source_df.columns
            if _normalize_text(col_name) == _normalize_text("Nguồn sheet")
        ),
        source_name_col if source_name_col in raw_source_df.columns else "",
    )
    raw_source_series = (
        raw_source_df[raw_source_name_col].fillna("").map(text_value)
        if raw_source_name_col and raw_source_name_col in raw_source_df.columns
        else pd.Series(dtype="object")
    )
    distinct_source_series = _text_series(source_name_col)
    source_counts_raw = (
        raw_source_series[raw_source_series != ""].value_counts()
        if raw_total_docs
        else pd.Series(dtype="int64")
    )
    source_counts_distinct = (
        distinct_source_series[distinct_source_series != ""].value_counts()
        if total_docs
        else pd.Series(dtype="int64")
    )
    source_register_rows = []
    source_labels = list(
        dict.fromkeys(
            [str(label) for label in source_counts_raw.index.tolist()]
            + [str(label) for label in source_counts_distinct.index.tolist()]
            + [str(label) for label in src_names]
        )
    )
    for source_label in source_labels:
        raw_count = int(source_counts_raw.get(source_label, 0))
        distinct_count = int(source_counts_distinct.get(source_label, 0))
        note = "Primary scrape flow" if str(source_label) == "Daily_Tasks" else "Previously processed source"
        source_register_rows.append(
            (
                str(source_label),
                raw_count,
                distinct_count,
                _ratio_text(distinct_count, total_docs),
                note,
            )
        )

    coverage_rows = [
        ("Số đến / Receipt no.", so_den_nonempty_count, _ratio_text(so_den_nonempty_count, total_docs), "Core identity"),
        ("Ký hiệu / Symbol", ky_hieu_nonempty_count, _ratio_text(ky_hieu_nonempty_count, total_docs), "Core identity"),
        ("Cơ quan / Issuer", agency_nonempty_count, _ratio_text(agency_nonempty_count, total_docs), "Core identity"),
        ("Ngày đến / Received date", received_nonempty_count, _ratio_text(received_nonempty_count, total_docs), "Portal filter key"),
        ("Hạn xử lý / Deadline", deadline_nonempty_count, _ratio_text(deadline_nonempty_count, total_docs), "SLA tracking"),
        ("Trích yếu / Summary", summary_nonempty_count, _ratio_text(summary_nonempty_count, total_docs), "Context field"),
        ("Hình thức / Form", form_nonempty_count, _ratio_text(form_nonempty_count, total_docs), "Classification"),
    ]

    exception_rows = []
    if missing_identity_count > 0:
        exception_rows.append(
            ("High", "Thiếu định danh cốt lõi / Missing core identity", missing_identity_count, "Cần rà lại scrape số đến, ký hiệu, cơ quan, ngày đến.")
        )
    if duplicate_removed_count > 0:
        exception_rows.append(
            (
                "High",
                "Dòng trùng đã bị loại khỏi thống kê / Duplicate raw rows collapsed",
                duplicate_removed_count,
                "Dashboard và chart đang đếm distinct hồ sơ thay vì đếm lặp raw rows.",
            )
        )
    if download_missing_count > 0:
        exception_rows.append(
            (
                "High",
                "Thiếu file vật lý / Missing physical files",
                download_missing_count,
                "Cần đồng bộ lại file thực tế hoặc chạy repair/download bổ sung.",
            )
        )
    if download_error_count > 0:
        exception_rows.append(
            ("High", "Lỗi tải hồ sơ / Download failures", download_error_count, "Nên retry thích ứng theo tracelog và latency.")
        )
    if download_unknown_count > 0:
        exception_rows.append(
            ("Medium", "Chưa rõ trạng thái tải / Unknown download state", download_unknown_count, "Cần chuẩn hóa log success/error để báo cáo ổn định hơn.")
        )
    missing_deadline_count = max(0, total_docs - deadline_nonempty_count)
    if missing_deadline_count > 0:
        exception_rows.append(
            ("Medium", "Thiếu hạn xử lý / Missing deadline", missing_deadline_count, "Ảnh hưởng theo dõi SLA và quá hạn.")
        )
    missing_summary_count = max(0, total_docs - summary_nonempty_count)
    if missing_summary_count > 0:
        exception_rows.append(
            ("Medium", "Thiếu trích yếu / Missing summary", missing_summary_count, "Khó review nội dung và gom nhóm chủ đề.")
        )
    processed_rows_count = int(
        source_counts_distinct.get(settings.get("processed_source_label", "VB đã xử lý"), 0)
    )
    if processed_rows_count > 0:
        exception_rows.append(
            ("Info", "Nguồn đã xử lý được gộp / Processed source included", processed_rows_count, "Đã cộng vào báo cáo tổng để giữ lịch sử xử lý.")
        )
    if not exception_rows:
        exception_rows.append(
            ("Info", "Không có ngoại lệ lớn / No material exception", 0, "Dữ liệu hiện ổn cho phân tích cấp quản trị.")
        )

    methodology_lines = [
        "1. Report combines selected source sheets but dashboard KPIs/charts count distinct hồ sơ, not raw duplicated rows.",
        "2. Distinct identity is anchored on số đến + ký hiệu; when needed, agency and core business fields keep legitimate collisions separate.",
        "3. Filters drive the _Match column, then tables/charts count only rows that satisfy active controls in the distinct evidence table.",
        "4. Download status now prioritizes real local file existence, then missing-file/error evidence, instead of trusting hyperlink text alone.",
        "5. Source register below shows both raw rows and distinct docs so data inflation is visible instead of hidden inside charts.",
    ]

    ws.merge_cells("F5:H5")
    ws["F5"] = "Dashboard / Điều hành"
    ws["F5"].font = header_font
    ws["F5"].fill = header_fill
    ws["F5"].alignment = center
    ws["F5"].border = border

    executive_start_row = 16
    _write_section_title(executive_start_row, "Executive Summary / Tóm tắt điều hành")
    exec_header_row = executive_start_row + 1
    for col_idx, header in enumerate(["Indicator", "Value", "Share", "Status", "Comment / Insight"], start=1):
        ws.cell(exec_header_row, col_idx).value = header
    _style_header_row(exec_header_row, 1, 5)
    executive_rows = [
        ("Distinct records", total_docs, "100.0%", readiness_label, "Dashboard population after collapsing duplicate raw rows."),
        ("Raw source rows", raw_total_docs, _ratio_text(raw_total_docs, max(raw_total_docs, 1)), "Traceable", "Original rows pulled from included sheets before report dedupe."),
        ("Duplicate raw rows removed", duplicate_removed_count, _ratio_text(duplicate_removed_count, max(raw_total_docs, 1)), "Adjusted", "Rows with the same business document signature were excluded from counts."),
        ("Identity complete", complete_identity_count, _ratio_text(complete_identity_count, total_docs), readiness_label, "Rows with số đến, ký hiệu, cơ quan ban hành, ngày đến."),
        ("Files available", download_success_count, _ratio_text(download_success_count, total_docs), "Operational", "Local file exists and is traceable from the workbook."),
        ("Files missing", download_missing_count, _ratio_text(download_missing_count, total_docs), "Needs action", "Workbook references a file that is not currently present on disk."),
        ("Known sources", len(source_register_rows), _ratio_text(len(source_register_rows), max(len(source_register_rows), 1)), "Traceable", "Distinct included source streams in this workbook."),
    ]
    for offset, row_payload in enumerate(executive_rows, start=1):
        row_idx = exec_header_row + offset
        for col_idx, value in enumerate(row_payload, start=1):
            ws.cell(row_idx, col_idx).value = value
        _style_data_row(row_idx, 1, 5, center_cols={2, 3, 4})

    methodology_title_row = exec_header_row + len(executive_rows) + 2
    _write_section_title(methodology_title_row, "Methodology / Phương pháp")
    methodology_row = methodology_title_row + 1
    for line in methodology_lines:
        ws.merge_cells(f"A{methodology_row}:E{methodology_row}")
        ws.cell(methodology_row, 1).value = line
        _style_data_row(methodology_row, 1, 5)
        methodology_row += 1

    source_register_title_row = methodology_row + 1
    _write_section_title(source_register_title_row, "Source Register / Danh mục nguồn")
    source_header_row_left = source_register_title_row + 1
    for col_idx, header in enumerate(["Source", "Raw rows", "Distinct docs", "Share", "Comment"], start=1):
        ws.cell(source_header_row_left, col_idx).value = header
    _style_header_row(source_header_row_left, 1, 5)
    current_row = source_header_row_left + 1
    for source_label, raw_count, distinct_count, share_text, note in source_register_rows:
        ws.cell(current_row, 1).value = source_label
        ws.cell(current_row, 2).value = raw_count
        ws.cell(current_row, 3).value = distinct_count
        ws.cell(current_row, 4).value = share_text
        ws.cell(current_row, 5).value = note
        _style_data_row(current_row, 1, 5, center_cols={2, 3, 4})
        current_row += 1

    quality_title_row = current_row + 1
    _write_section_title(quality_title_row, "Data Quality / Chất lượng dữ liệu")
    quality_header_row = quality_title_row + 1
    for col_idx, header in enumerate(["Field", "Available", "Coverage", "Priority", "Usage"], start=1):
        ws.cell(quality_header_row, col_idx).value = header
    _style_header_row(quality_header_row, 1, 5)
    current_row = quality_header_row + 1
    for field_label, count, share_text, usage_note in coverage_rows:
        priority = "High" if "Core identity" in usage_note or "Portal filter key" in usage_note else "Medium"
        ws.cell(current_row, 1).value = field_label
        ws.cell(current_row, 2).value = count
        ws.cell(current_row, 3).value = share_text
        ws.cell(current_row, 4).value = priority
        ws.cell(current_row, 5).value = usage_note
        _style_data_row(current_row, 1, 5, center_cols={2, 3, 4})
        current_row += 1

    exception_title_row = current_row + 1
    _write_section_title(exception_title_row, "Risk & Exceptions / Rủi ro và ngoại lệ")
    exception_header_row = exception_title_row + 1
    for col_idx, header in enumerate(["Level", "Issue", "Count", "Action cue", "Observation"], start=1):
        ws.cell(exception_header_row, col_idx).value = header
    _style_header_row(exception_header_row, 1, 5)
    current_row = exception_header_row + 1
    for level, issue, count, note in exception_rows[:8]:
        action_cue = "Review now" if level == "High" else ("Monitor" if level == "Medium" else "Inform")
        ws.cell(current_row, 1).value = level
        ws.cell(current_row, 2).value = issue
        ws.cell(current_row, 3).value = count
        ws.cell(current_row, 4).value = action_cue
        ws.cell(current_row, 5).value = note
        _style_data_row(current_row, 1, 5, center_cols={1, 3, 4})
        current_row += 1

    executive_block_end_row = current_row

    helper_col_start = 30
    dropdown_counter = 0
    filter_row_map: list[dict] = []
    all_option_label = _report_display_label("Tất cả") or "Tất cả"
    for idx, raw_cfg in enumerate(filter_defs, start=6):
        if not isinstance(raw_cfg, dict):
            continue
        label = str(raw_cfg.get("label", "")).strip()
        mode = str(raw_cfg.get("mode", "equals")).strip().lower()
        source_col = _resolve_source_column_name(raw_cfg.get("source_column", ""))
        default_val = str(raw_cfg.get("default", ""))
        if not label:
            continue
        ws.cell(idx, 1).value = _report_display_label(label)
        ws.cell(idx, 1).border = border
        ws.cell(idx, 1).alignment = wrap
        ws.cell(idx, 2).value = _report_display_label(default_val)
        ws.cell(idx, 2).fill = filter_fill
        ws.cell(idx, 2).border = border
        ws.cell(idx, 2).alignment = wrap
        if mode in {"date_from", "date_to"}:
            ws.cell(idx, 2).number_format = "dd/mm/yyyy"
        if mode == "equals_dropdown" and source_col in source_col_index:
            source_idx = source_col_index[source_col]
            helper_col = helper_col_start + dropdown_counter
            dropdown_counter += 1
            values = sorted(
                {
                    str(row[source_idx])
                    for row in source_rows
                    if source_idx < len(row) and text_value(row[source_idx])
                }
            )
            ws.column_dimensions[get_column_letter(helper_col)].hidden = True
            helper_values = [all_option_label] + values
            for v_idx, value in enumerate(helper_values[:500], start=1):
                ws.cell(v_idx, helper_col).value = value
            ref = f"'{report_name}'!${get_column_letter(helper_col)}$1:${get_column_letter(helper_col)}${max(1, min(len(helper_values), 500))}"
            dv = DataValidation(type="list", formula1=ref, allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(ws.cell(idx, 2))
        filter_row_map.append(
            {
                "row": idx,
                "mode": mode,
                "source_column": source_col,
                "all_ref": f"${get_column_letter(helper_col)}$1" if mode == "equals_dropdown" and source_col in source_col_index else "",
            }
        )

    def _chart_type_normalize(value: object) -> str:
        text = str(value or "bar").strip().lower()
        if text == "circle":
            return "pie"
        if text not in {"bar", "column", "line", "pie"}:
            return "bar"
        return text

    chart_blocks = settings.get("chart_blocks", [])
    if not isinstance(chart_blocks, list) or not chart_blocks:
        chart_blocks = _default_report_task_config().get("chart_blocks", [])
    prepared_chart_blocks: list[dict] = []
    for block in chart_blocks:
        if not isinstance(block, dict) or not bool(block.get("enabled", True)):
            continue
        source_column = _resolve_source_column_name(block.get("source_column", ""))
        if not source_column or source_column not in source_col_index:
            continue
        prepared_block = dict(block)
        prepared_block["_resolved_source_column"] = source_column
        prepared_block["_resolved_title"] = (
            str(block.get("title", f"Chart {len(prepared_chart_blocks) + 1}")).strip()
            or f"Chart {len(prepared_chart_blocks) + 1}"
        )
        prepared_block["_resolved_chart_type"] = _chart_type_normalize(
            block.get("chart_type", "bar")
        )
        prepared_block["_control_row"] = 8 + len(prepared_chart_blocks)
        prepared_chart_blocks.append(prepared_block)

    chart_control_title_row = 5
    chart_control_header_row = 7
    chart_control_start_row = 8
    chart_control_max_row = chart_control_start_row + max(0, len(prepared_chart_blocks) - 1)
    ws.merge_cells("C5:E5")
    ws["C5"] = "Chart View / Điều khiển biểu đồ"
    ws["C5"].font = header_font
    ws["C5"].fill = header_fill
    ws["C5"].alignment = center
    ws["C5"].border = border
    ws["C6"] = "Preset"
    ws["D6"] = "Tất cả"
    ws["E6"] = '=COUNTIF($E$8:$E$200,"HIEN")'
    for cell_ref in ("C6", "D6", "E6"):
        ws[cell_ref].border = border
        ws[cell_ref].alignment = center
    ws["C6"].font = header_font
    ws["C6"].fill = header_fill
    ws["D6"].font = data_font
    ws["D6"].fill = filter_fill
    ws["E6"].font = data_font
    for col_idx, header in enumerate(["Biểu đồ", "Override", "KQ"], start=3):
        cell = ws.cell(chart_control_header_row, col_idx)
        cell.value = header
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border
    ws.column_dimensions["C"].width = max(ws.column_dimensions["C"].width or 0, 28)
    ws.column_dimensions["D"].width = max(ws.column_dimensions["D"].width or 0, 12)
    ws.column_dimensions["E"].width = max(ws.column_dimensions["E"].width or 0, 12)
    chart_preset_helper_col = helper_col_start + dropdown_counter
    dropdown_counter += 1
    chart_override_helper_col = helper_col_start + dropdown_counter
    dropdown_counter += 1
    chart_preset_options = ["1", "2", "3", "Tất cả"]
    chart_override_options = ["Tự động", "HIEN", "AN"]
    ws.column_dimensions[get_column_letter(chart_preset_helper_col)].hidden = True
    ws.column_dimensions[get_column_letter(chart_override_helper_col)].hidden = True
    for row_idx, value in enumerate(chart_preset_options, start=1):
        ws.cell(row_idx, chart_preset_helper_col).value = value
    for row_idx, value in enumerate(chart_override_options, start=1):
        ws.cell(row_idx, chart_override_helper_col).value = value
    chart_preset_ref = (
        f"'{report_name}'!${get_column_letter(chart_preset_helper_col)}$1:"
        f"${get_column_letter(chart_preset_helper_col)}${len(chart_preset_options)}"
    )
    chart_override_ref = (
        f"'{report_name}'!${get_column_letter(chart_override_helper_col)}$1:"
        f"${get_column_letter(chart_override_helper_col)}${len(chart_override_options)}"
    )
    dv_chart_preset = DataValidation(type="list", formula1=chart_preset_ref, allow_blank=False)
    ws.add_data_validation(dv_chart_preset)
    dv_chart_preset.add(ws["D6"])
    dv_chart_override = DataValidation(type="list", formula1=chart_override_ref, allow_blank=False)
    ws.add_data_validation(dv_chart_override)
    chart_effective_control_map: dict[int, str] = {}
    for block_idx, prepared_block in enumerate(prepared_chart_blocks):
        row_idx = prepared_block["_control_row"]
        ws.cell(row_idx, 3).value = prepared_block["_resolved_title"]
        ws.cell(row_idx, 3).font = data_font
        ws.cell(row_idx, 3).border = border
        ws.cell(row_idx, 3).alignment = wrap
        default_override = "Tự động"
        if block_idx < 5:
            legacy_keys = [
                "agency",
                "document_form",
                "received_date",
                "deadline_date",
                "download_status",
            ]
            legacy_key = legacy_keys[block_idx]
            default_override = (
                "AN"
                if str(settings.get("chart_visibility_defaults", {}).get(legacy_key, "HIEN")).upper()
                == "AN"
                else "Tự động"
            )
        ws.cell(row_idx, 4).value = default_override
        ws.cell(row_idx, 4).font = data_font
        ws.cell(row_idx, 4).fill = filter_fill
        ws.cell(row_idx, 4).border = border
        ws.cell(row_idx, 4).alignment = center
        dv_chart_override.add(ws.cell(row_idx, 4))
        effective_formula = (
            f'=IF($D{row_idx}="HIEN","HIEN",'
            f'IF($D{row_idx}="AN","AN",'
            f'IF($D$6="Tất cả","HIEN",IF({block_idx + 1}<=IFERROR(VALUE($D$6),0),"HIEN","AN"))))'
        )
        ws.cell(row_idx, 5).value = effective_formula
        ws.cell(row_idx, 5).font = data_font
        ws.cell(row_idx, 5).border = border
        ws.cell(row_idx, 5).alignment = center
        chart_effective_control_map[block_idx] = f"$E${row_idx}"
    chart_note_row = max(13, chart_control_max_row + 1)
    ws.merge_cells(start_row=chart_note_row, start_column=3, end_row=chart_note_row, end_column=5)
    ws.cell(chart_note_row, 3).value = (
        "D6: chọn 1/2/3/Tất cả. Cột D cho phép ép HIEN/AN từng biểu đồ."
    )
    ws.cell(chart_note_row, 3).font = data_font
    ws.cell(chart_note_row, 3).alignment = wrap
    ws.cell(chart_note_row, 3).border = border

    source_header_row = max(112, executive_block_end_row + 3, 7 + len(filter_row_map))
    source_data_row = source_header_row + 1
    ws.merge_cells(f"A{source_header_row - 1}:E{source_header_row - 1}")
    ws.cell(source_header_row - 1, 1).value = (
        f"Distinct Source Evidence Table / Bảng dữ liệu nguồn distinct ({total_docs})"
    )
    ws.cell(source_header_row - 1, 1).font = header_font
    ws.cell(source_header_row - 1, 1).fill = header_fill
    ws.cell(source_header_row - 1, 1).alignment = center
    ws.cell(source_header_row - 1, 1).border = border
    for col_idx, name in enumerate(source_columns, start=1):
        cell = ws.cell(source_header_row, col_idx)
        cell.value = _report_display_label(name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center
        cell.border = border

    for row_offset, row_data in enumerate(source_rows, start=source_data_row):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row_offset, col_idx)
            cell.value = lean_raw_value(value) if isinstance(value, str) else value
            cell.font = data_font
            cell.alignment = wrap
            cell.border = border

    source_letters = {name: get_column_letter(idx + 1) for idx, name in enumerate(source_columns)}
    match_col_letter = source_letters.get("_Match", get_column_letter(len(source_columns)))
    for row_idx in range(source_data_row, source_data_row + len(source_rows)):
        clauses = []
        for cfg in filter_row_map:
            mode = cfg["mode"]
            src_col = cfg["source_column"]
            col_letter = source_letters.get(src_col)
            ref = f"$B${cfg['row']}"
            if not col_letter:
                continue
            if mode == "equals_dropdown":
                all_ref = cfg.get("all_ref", "")
                if all_ref:
                    clauses.append(f"OR({ref}={all_ref},{col_letter}{row_idx}={ref})")
                else:
                    clauses.append(f'OR({ref}="",{col_letter}{row_idx}={ref})')
            elif mode == "equals":
                clauses.append(f'OR({ref}="",{col_letter}{row_idx}={ref})')
            elif mode == "date_from":
                clauses.append(f'OR({ref}="",{col_letter}{row_idx}>={ref})')
            elif mode == "date_to":
                clauses.append(f'OR({ref}="",{col_letter}{row_idx}<={ref})')
            elif mode == "contains":
                clauses.append(f'OR({ref}="",ISNUMBER(SEARCH({ref},{col_letter}{row_idx})))')
        formula = "=TRUE" if not clauses else f"=AND({','.join(clauses)})"
        ws.cell(row_idx, source_col_index.get("_Match", len(source_columns) - 1) + 1).value = (
            formula
        )

    source_last_col = get_column_letter(len(source_columns))
    source_end_row = source_data_row + len(source_rows) - 1
    ref = f"A{source_header_row}:{source_last_col}{source_end_row}"
    try:
        table = Table(displayName="ReportSourceTable", ref=ref)
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(table)
    except Exception:
        ws.auto_filter.ref = ref

    rendered_charts: list[dict] = []

    def _add_chart_from_range(
        chart_type: str,
        title: str,
        start_col: int,
        header_row: int,
        end_row: int,
        anchor: str,
    ) -> None:
        if end_row <= header_row:
            return
        chart_type = _chart_type_normalize(chart_type)
        if chart_type == "pie":
            chart = PieChart()
            data = Reference(ws, min_col=start_col + 1, min_row=header_row + 1, max_row=end_row)
            labels = Reference(ws, min_col=start_col, min_row=header_row + 1, max_row=end_row)
            chart.add_data(data, titles_from_data=False)
            chart.set_categories(labels)
        elif chart_type == "line":
            chart = LineChart()
            data = Reference(ws, min_col=start_col + 1, min_row=header_row, max_row=end_row)
            labels = Reference(ws, min_col=start_col, min_row=header_row + 1, max_row=end_row)
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(labels)
        else:
            chart = BarChart()
            chart.barDir = "bar" if chart_type == "bar" else "col"
            data = Reference(ws, min_col=start_col + 1, min_row=header_row, max_row=end_row)
            labels = Reference(ws, min_col=start_col, min_row=header_row + 1, max_row=end_row)
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(labels)
        chart.title = title
        chart.style = 10
        if chart_type == "pie":
            chart.legend.position = "r"
        else:
            try:
                chart.legend = None
            except Exception:
                pass
        chart.height = 7.8
        chart.width = 12.8
        if hasattr(chart, "varyColors"):
            chart.varyColors = True
        if hasattr(chart, "gapWidth"):
            chart.gapWidth = 45
        ws.add_chart(chart, anchor)

    chart_data_col_start = max(helper_col_start + dropdown_counter + 2, len(source_columns) + 6, 36)
    chart_data_row_cursor = 4
    for block_idx, block in enumerate(prepared_chart_blocks):
        source_column = str(block.get("_resolved_source_column", "")).strip()
        if not source_column or source_column not in source_letters:
            continue
        chart_title = str(block.get("_resolved_title", f"Chart {block_idx + 1}")).strip() or f"Chart {block_idx + 1}"
        chart_type = str(block.get("_resolved_chart_type", "bar")).strip() or "bar"
        mode = str(block.get("mode", "category")).strip().lower()
        try:
            top_n = max(1, min(int(block.get("top_n", 10)), 100))
        except Exception:
            top_n = 10
        block_row = chart_data_row_cursor
        block_col = chart_data_col_start + (block_idx * 3)
        ws.column_dimensions[get_column_letter(block_col)].hidden = True
        ws.column_dimensions[get_column_letter(block_col + 1)].hidden = True
        ws.column_dimensions[get_column_letter(block_col + 2)].hidden = True
        anchor = str(block.get("anchor", f"J{block_row}")).strip() or f"J{block_row}"
        show_ref = chart_effective_control_map.get(block_idx, "")

        ws.cell(block_row, block_col).value = chart_title
        ws.cell(block_row, block_col).font = header_font
        ws.cell(block_row, block_col).fill = header_fill
        ws.cell(block_row, block_col).border = border
        ws.cell(block_row, block_col).alignment = center

        header_row = block_row + 1
        ws.cell(header_row, block_col).value = source_column
        ws.cell(header_row, block_col + 1).value = "Số lượng / Count"
        for cc in (block_col, block_col + 1):
            hcell = ws.cell(header_row, cc)
            hcell.fill = header_fill
            hcell.font = header_font
            hcell.border = border
            hcell.alignment = center

        data_rows = []
        if mode == "month":
            month_values: list[str] = []
            try:
                month_series = (
                    parse_date_series(source_df.get(source_column, pd.Series(dtype="object")))
                    .dropna()
                    .dt.strftime("%Y-%m")
                )
                month_values = [str(v) for v in sorted(month_series.unique())[-top_n:]]
            except Exception:
                month_values = []
            data_rows = month_values
            month_count_map = {}
            if not source_df.empty:
                try:
                    month_labels = (
                        parse_date_series(source_df.get(source_column, pd.Series(dtype="object")))
                        .dropna()
                        .dt.strftime("%Y-%m")
                    )
                    vc = month_labels.value_counts()
                    month_count_map = {str(k): int(v) for k, v in vc.items()}
                except Exception:
                    month_count_map = {}
        else:
            values = (
                source_df.get(source_column, pd.Series(dtype="object")).fillna("").map(text_value)
            )
            values = values[values != ""]
            vc = values.value_counts().head(top_n)
            data_rows = [str(v) for v in vc.index]
            category_count_map = {str(k): int(v) for k, v in vc.items()}

        if not data_rows:
            data_rows = ["Không có dữ liệu / No data"]

        source_letter = source_letters[source_column]
        start_data_row = header_row + 1
        chart_values: list[int] = []
        for offset, label in enumerate(data_rows):
            row_idx = start_data_row + offset
            ws.cell(row_idx, block_col).value = label
            ws.cell(row_idx, block_col).font = data_font
            ws.cell(row_idx, block_col).border = border
            ws.cell(row_idx, block_col).alignment = wrap
            count_cell = ws.cell(row_idx, block_col + 1)
            if label == "Không có dữ liệu / No data":
                count_formula_body = "0"
                count_value = 0
            elif mode == "month":
                count_formula_body = (
                    f"COUNTIFS(${match_col_letter}${source_data_row}:${match_col_letter}${source_end_row},TRUE,"
                    f'${source_letter}${source_data_row}:${source_letter}${source_end_row},">="&DATEVALUE({get_column_letter(block_col)}{row_idx}&"-01"),'
                    f'${source_letter}${source_data_row}:${source_letter}${source_end_row},"<"&EDATE(DATEVALUE({get_column_letter(block_col)}{row_idx}&"-01"),1))'
                )
                count_value = int(month_count_map.get(str(label), 0))
            else:
                count_formula_body = (
                    f"COUNTIFS(${match_col_letter}${source_data_row}:${match_col_letter}${source_end_row},TRUE,"
                    f"${source_letter}${source_data_row}:${source_letter}${source_end_row},{get_column_letter(block_col)}{row_idx})"
                )
                count_value = int(category_count_map.get(str(label), 0))
            if show_ref:
                count_cell.value = f'=IF({show_ref}="HIEN",{count_formula_body},NA())'
            else:
                count_cell.value = f"={count_formula_body}"
            count_cell.font = data_font
            count_cell.border = border
            count_cell.alignment = center
            chart_values.append(count_value)

        _add_chart_from_range(
            chart_type=chart_type,
            title=chart_title,
            start_col=block_col,
            header_row=header_row,
            end_row=start_data_row + len(data_rows) - 1,
            anchor=anchor,
        )
        rendered_charts.append(
            {
                "title": chart_title,
                "chart_type": chart_type,
                "mode": mode,
                "source_column": source_column,
                "labels": [str(x) for x in data_rows],
                "values": [int(x) for x in chart_values],
            }
        )
        chart_data_row_cursor = start_data_row + len(data_rows) + 3

    matrix_blocks = settings.get("matrix_blocks", [])
    if not isinstance(matrix_blocks, list):
        matrix_blocks = []
    for matrix_cfg in matrix_blocks:
        if not isinstance(matrix_cfg, dict) or not bool(matrix_cfg.get("enabled", True)):
            continue
        row_field = _resolve_source_column_name(matrix_cfg.get("row_field", ""))
        col_field = _resolve_source_column_name(matrix_cfg.get("col_field", ""))
        if row_field not in source_df.columns or col_field not in source_df.columns:
            continue
        value_mode = str(matrix_cfg.get("value_mode", "count")).strip().lower()
        value_column = _resolve_source_column_name(matrix_cfg.get("value_column", ""))
        try:
            top_n_rows = max(1, min(int(matrix_cfg.get("top_n_rows", 12)), 100))
        except Exception:
            top_n_rows = 12
        try:
            top_n_cols = max(1, min(int(matrix_cfg.get("top_n_cols", 8)), 100))
        except Exception:
            top_n_cols = 8
        try:
            block_row = max(6, int(matrix_cfg.get("start_row", 72)))
        except Exception:
            block_row = 72
        try:
            block_col = max(1, int(matrix_cfg.get("start_col", 1)))
        except Exception:
            block_col = 1
        title = str(matrix_cfg.get("title", "Matrix")).strip() or "Matrix"

        rows_v = source_df[row_field].fillna("").map(text_value)
        cols_v = source_df[col_field].fillna("").map(text_value)
        valid_mask = (rows_v != "") & (cols_v != "")
        if value_mode == "unique_count" and value_column in source_df.columns:
            vals = source_df[value_column].fillna("").map(text_value)
            temp_df = pd.DataFrame({"r": rows_v, "c": cols_v, "v": vals})[valid_mask]
            temp_df = temp_df[temp_df["v"] != ""]
            pivot = temp_df.groupby(["r", "c"])["v"].nunique().unstack(fill_value=0)
        else:
            temp_df = pd.DataFrame({"r": rows_v, "c": cols_v})[valid_mask]
            pivot = temp_df.groupby(["r", "c"]).size().unstack(fill_value=0)
        if pivot.empty:
            continue
        pivot = pivot.loc[pivot.sum(axis=1).sort_values(ascending=False).index[:top_n_rows]]
        pivot = pivot[pivot.sum(axis=0).sort_values(ascending=False).index[:top_n_cols]]

        ws.cell(block_row, block_col).value = title
        ws.cell(block_row, block_col).font = header_font
        ws.cell(block_row, block_col).fill = header_fill
        ws.cell(block_row, block_col).border = border
        ws.cell(block_row, block_col).alignment = center

        hrow = block_row + 1
        ws.cell(hrow, block_col).value = row_field + " \\ " + col_field
        ws.cell(hrow, block_col).font = header_font
        ws.cell(hrow, block_col).fill = header_fill
        ws.cell(hrow, block_col).border = border
        ws.cell(hrow, block_col).alignment = center
        for c_idx, col_name in enumerate(pivot.columns, start=1):
            cell = ws.cell(hrow, block_col + c_idx)
            cell.value = str(col_name)
            cell.font = header_font
            cell.fill = header_fill
            cell.border = border
            cell.alignment = center
        for r_idx, row_name in enumerate(pivot.index, start=1):
            row_cell = ws.cell(hrow + r_idx, block_col)
            row_cell.value = str(row_name)
            row_cell.font = data_font
            row_cell.border = border
            row_cell.alignment = wrap
            for c_idx, col_name in enumerate(pivot.columns, start=1):
                v_cell = ws.cell(hrow + r_idx, block_col + c_idx)
                v_cell.value = int(pivot.loc[row_name, col_name])
                v_cell.font = data_font
                v_cell.border = border
                v_cell.alignment = center

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 28
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 42
    ws.column_dimensions["F"].width = 28
    ws.column_dimensions["G"].width = 16
    for col_idx, col_name in enumerate(source_columns, start=1):
        letter = get_column_letter(col_idx)
        if ws.column_dimensions[letter].width in (None, 13.0):
            ws.column_dimensions[letter].width = 18
        if col_name == "_Match":
            ws.column_dimensions[letter].hidden = True
    ws.freeze_panes = f"A{source_data_row}"
    _apply_excel_readability_defaults(
        ws,
        header_rows={
            1,
            5,
            executive_start_row,
            exec_header_row,
            methodology_title_row,
            source_register_title_row,
            source_header_row_left,
            quality_title_row,
            quality_header_row,
            exception_title_row,
            exception_header_row,
            source_header_row - 1,
            source_header_row,
        },
    )
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            if cell.value in (None, ""):
                continue
            current_name = str(getattr(cell.font, "name", "") or "")
            if not current_name or current_name.lower() == "calibri":
                cell.font = cell.font.copy(name=report_font_name)
    return {
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "profile": {
            "title": report_title,
            "subtitle": report_subtitle,
            "audience": str(profile.get("audience", "")),
            "period_label": str(profile.get("period_label", "")),
        },
        "sources": src_names,
        "metrics": rendered_metrics,
        "charts": rendered_charts,
        "readiness": readiness_label,
        "raw_row_count": int(raw_total_docs),
        "duplicate_rows_removed": int(duplicate_removed_count),
        "coverage": [
            {
                "field": field_label,
                "available": int(count),
                "coverage": share_text,
                "usage": usage_note,
            }
            for field_label, count, share_text, usage_note in coverage_rows
        ],
        "exceptions": [
            {
                "level": level,
                "issue": issue,
                "count": int(count),
                "note": note,
            }
            for level, issue, count, note in exception_rows
        ],
        "row_count": int(len(source_df)),
    }


def _export_separate_report_task_file(
    output_dir: str,
    filename: str,
    df_active: pd.DataFrame,
    df_processed: pd.DataFrame,
) -> tuple[str, str, str, str, str, str, str, str]:
    parent_dir = os.path.dirname(output_dir.rstrip("\\/")) or output_dir
    year_suffix = datetime.now().strftime("%y")
    report_dir = os.path.join(parent_dir, f"Report task VB den_{year_suffix}")
    os.makedirs(report_dir, exist_ok=True)
    report_filename = f"{datetime.now().strftime('%d.%m.%y')}.RP.VB den_{year_suffix}.xlsx"
    report_file_path = os.path.join(report_dir, report_filename)
    base_name, _ = os.path.splitext(report_filename)
    guide_file_path = os.path.join(report_dir, f"{base_name}_guide.txt")
    source_structure_guide_path = os.path.join(
        report_dir, f"{base_name}_source_structure_guide.txt"
    )
    global_template_path = os.path.join(report_dir, f"{base_name}_template_basel_worldbank.txt")
    customization_guide_path = os.path.join(report_dir, f"{base_name}_customization_guide.txt")
    infographic_json_path = os.path.join(report_dir, f"{base_name}_infographic.json")
    presentation_outline_path = os.path.join(report_dir, f"{base_name}_presentation_outline.md")
    infographic_svg_path = os.path.join(report_dir, f"{base_name}_infographic.svg")
    report_config, guide_created = _load_or_create_report_task_config(guide_file_path)

    report_wb = openpyxl.Workbook()
    try:
        default_ws = report_wb.active
        report_wb.remove(default_ws)
    except Exception:
        pass
    report_summary = _build_report_task_sheet_configurable(
        report_wb,
        df_active=df_active,
        df_processed=df_processed,
        report_config=report_config,
    )
    report_wb.save(report_file_path)
    _write_source_structure_guide(
        source_structure_guide_path,
        main_excel_path=os.path.join(output_dir, filename),
        report_excel_path=report_file_path,
    )
    _write_global_report_template(
        global_template_path,
        report_excel_path=report_file_path,
        report_guide_path=guide_file_path,
    )
    _write_report_customization_guide(customization_guide_path, guide_file_path)
    infographic_json_path, presentation_outline_path, infographic_svg_path = (
        _write_report_story_pack(
            report_dir,
            base_name,
            report_summary,
        )
    )

    if guide_created:
        logger.info("[ReportTask] Created guide config: %s", guide_file_path)
    logger.info("[ReportTask] Saved separate report file: %s", report_file_path)
    logger.info("[ReportTask] Saved source structure guide: %s", source_structure_guide_path)
    logger.info("[ReportTask] Saved global template guide: %s", global_template_path)
    logger.info("[ReportTask] Saved customization guide: %s", customization_guide_path)
    logger.info("[ReportTask] Saved infographic json: %s", infographic_json_path)
    logger.info("[ReportTask] Saved presentation outline: %s", presentation_outline_path)
    logger.info("[ReportTask] Saved infographic svg: %s", infographic_svg_path)
    return (
        report_file_path,
        guide_file_path,
        source_structure_guide_path,
        global_template_path,
        customization_guide_path,
        infographic_json_path,
        presentation_outline_path,
        infographic_svg_path,
    )


def _build_report_task_sheet(
    wb,
    df_active: pd.DataFrame,
    df_processed: pd.DataFrame,
    report_config: dict | None = None,
) -> None:
    report_name = "Report task"
    report_settings = _normalize_report_task_config(report_config)
    processed_name = "VB Ä‘Ã£ xá»­ lÃ½"

    processed_name = report_settings.get("processed_source_label", processed_name)

    if report_name in wb.sheetnames:
        ws = wb[report_name]
        wb.remove(ws)
    insert_at = min(2, len(wb.worksheets))
    ws = wb.create_sheet(report_name, insert_at)

    from openpyxl.chart import BarChart, LineChart, PieChart, Reference
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.utils import get_column_letter

    def text_value(value) -> str:
        return _clean_cell_text(value)

    def series_text(frame: pd.DataFrame, column: str) -> pd.Series:
        if frame is None or frame.empty or column not in frame.columns:
            return pd.Series(dtype="object")
        return frame[column].fillna("").map(text_value)

    def date_series(frame: pd.DataFrame, column: str) -> pd.Series:
        values = series_text(frame, column)
        if values.empty:
            return pd.Series(dtype="datetime64[ns]")
        return pd.to_datetime(values, errors="coerce", dayfirst=True)

    def excel_date(value):
        text = text_value(value)
        if not text:
            return None
        parsed = pd.to_datetime(text, errors="coerce", dayfirst=True)
        if pd.isna(parsed):
            return text
        return parsed.to_pydatetime()

    def top_values(frame: pd.DataFrame, column: str, top: int = 18) -> list[str]:
        values = series_text(frame, column)
        values = values[values != ""]
        if values.empty:
            return ["KhÃ´ng cÃ³ dá»¯ liá»‡u"]
        return [str(label) for label in values.value_counts().head(top).index]

    def static_count_rows(frame: pd.DataFrame, column: str, top: int = 18) -> list[list[object]]:
        values = series_text(frame, column)
        values = values[values != ""]
        if values.empty:
            return [["KhÃ´ng cÃ³ dá»¯ liá»‡u", 0]]
        counts = values.value_counts().head(top)
        return [[str(label), int(count)] for label, count in counts.items()]

    def date_counts(frame: pd.DataFrame, column: str, mode: str = "month") -> list[list[object]]:
        dates = date_series(frame, column).dropna()
        if dates.empty:
            return [["KhÃ´ng rÃµ", 0]]
        if mode == "year":
            labels = dates.dt.year.astype(str)
        elif mode == "day":
            labels = dates.dt.strftime("%Y-%m-%d")
        else:
            labels = dates.dt.strftime("%Y-%m")
        counts = labels.value_counts().sort_index()
        return [[str(label), int(count)] for label, count in counts.items()]

    def download_status(row: pd.Series) -> str:
        status = text_value(row.get("status", ""))
        trace = text_value(row.get("tracelog", row.get("Tracelog", "")))
        path = text_value(row.get("download_path", ""))
        blob = " ".join([status, trace, path]).lower()
        normalized = unicodedata.normalize("NFKD", blob)
        normalized = "".join(ch for ch in normalized if not unicodedata.combining(ch))
        if any(term in normalized for term in ("success", "download ok", "tai ok", "downloaded")):
            return "ÄÃ£ táº£i"
        if "hyperlink(" in normalized or path:
            return "ÄÃ£ táº£i"
        if any(
            term in normalized for term in ("error", "loi", "failed", "that bai", "quarantine")
        ):
            return "Lá»—i"
        if any(term in normalized for term in ("skip", "bo qua", "excluded")):
            return "Bá» qua"
        return "ChÆ°a rÃµ"

    source_name_label = "Nguồn sheet"
    active = df_active.copy() if df_active is not None else pd.DataFrame()
    processed = df_processed.copy() if df_processed is not None else pd.DataFrame()
    if not active.empty:
        active[source_name_label] = "Daily_Tasks"
    if not processed.empty:
        processed[source_name_label] = processed_name
    report_df = pd.concat([active, processed], ignore_index=True, sort=False)
    include_sources = report_settings.get("include_sources", {})
    source_frames: list[pd.DataFrame] = []
    if bool(include_sources.get("daily_tasks", True)) and not active.empty:
        source_frames.append(active)
    if bool(include_sources.get("processed", True)) and not processed.empty:
        source_frames.append(processed)
    report_df = (
        pd.concat(source_frames, ignore_index=True, sort=False)
        if source_frames
        else pd.DataFrame()
    )
    source_options = report_settings.get("source_options", {})
    if isinstance(source_options, dict) and not report_df.empty:
        normalized_col_map = {_normalize_text(col): col for col in report_df.columns}

        def resolve_df_col(name: object) -> str:
            raw = str(name or "").strip()
            if raw in report_df.columns:
                return raw
            return normalized_col_map.get(_normalize_text(raw), raw)

        source_name_col = next(
            (
                col
                for col in report_df.columns
                if _normalize_text(col) == _normalize_text(source_name_label)
            ),
            source_name_label,
        )
        remove_labels = source_options.get("remove_source_labels", [])
        if isinstance(remove_labels, list):
            remove_set = {str(x).strip() for x in remove_labels if str(x).strip()}
            if remove_set and source_name_col in report_df.columns:
                report_df = report_df[
                    ~report_df[source_name_col].astype(str).isin(remove_set)
                ].copy()

        additional_slices = source_options.get("additional_source_slices", [])
        extra_frames: list[pd.DataFrame] = []
        if isinstance(additional_slices, list):
            for slice_cfg in additional_slices:
                if not isinstance(slice_cfg, dict) or not bool(slice_cfg.get("enabled", True)):
                    continue
                label = str(slice_cfg.get("label", "")).strip()
                column = resolve_df_col(slice_cfg.get("column", ""))
                mode = str(slice_cfg.get("mode", "equals")).strip().lower()
                value = str(slice_cfg.get("value", ""))
                if not label or column not in report_df.columns:
                    continue
                series = report_df[column].fillna("").astype(str)
                if mode == "contains":
                    mask = (
                        series.str.contains(value, case=False, na=False)
                        if value
                        else series.str.len() > 0
                    )
                elif mode == "not_equals":
                    mask = series != value
                elif mode == "in":
                    tokens = [t.strip() for t in value.split("|") if t.strip()]
                    mask = series.isin(tokens) if tokens else series.str.len() > 0
                else:
                    mask = series == value
                sliced = report_df[mask].copy()
                if sliced.empty:
                    continue
                sliced[source_name_col] = label
                extra_frames.append(sliced)
        if extra_frames:
            report_df = pd.concat([report_df] + extra_frames, ignore_index=True, sort=False)
        if source_name_col != source_name_label and source_name_col in report_df.columns:
            report_df = report_df.rename(columns={source_name_col: source_name_label})
    if "Download status" not in report_df.columns:
        report_df["Download status"] = (
            report_df.apply(download_status, axis=1) if not report_df.empty else []
        )

    source_columns = [
        "Nguá»“n sheet",
        "ngÃ y Ä‘áº¿n",
        "cÆ¡ quan ban hÃ nh",
        "HÃ¬nh thá»©c",
        "háº¡n xá»­ lÃ½",
        "trÃ­ch yáº¿u",
        "Download status",
        "STT",
        "Sá»‘ Ä‘áº¿n",
        "kÃ½ hiá»‡u",
        "Record ID",
        "XoÃ¡ dá»¯ liá»‡u",
        "tracelog",
        "NÄƒm ngÃ y Ä‘áº¿n",
        "NÄƒm háº¡n xá»­ lÃ½",
        "_Match",
    ]
    configured_source_columns = list(report_settings.get("source_columns", []))
    if configured_source_columns:
        source_columns = configured_source_columns
    if "_Match" not in source_columns:
        source_columns.append("_Match")
    source_rows: list[list[object]] = []
    source_frame = pd.DataFrame(columns=source_columns)
    if not report_df.empty:
        source_frame = report_df.copy()
        source_frame["NÄƒm ngÃ y Ä‘áº¿n"] = (
            date_series(source_frame, "ngÃ y Ä‘áº¿n").dt.year.fillna("").astype(str)
        )
        source_frame["NÄƒm háº¡n xá»­ lÃ½"] = (
            date_series(source_frame, "háº¡n xá»­ lÃ½").dt.year.fillna("").astype(str)
        )
        source_frame["_Match"] = ""
        source_frame = source_frame.reindex(columns=source_columns, fill_value="")
        for _, row in source_frame.iterrows():
            values = []
            for col in source_columns:
                if col in {"ngÃ y Ä‘áº¿n", "háº¡n xá»­ lÃ½"}:
                    values.append(excel_date(row.get(col, "")))
                else:
                    values.append(text_value(row.get(col, "")))
            source_rows.append(values)
    if not source_rows:
        source_rows = [["" for _ in source_columns]]

    color_rules = _excel_color_rules()
    header_fill = PatternFill(
        "solid", fgColor=_safe_hex_color(color_rules.get("report_header_fill"), "1B3A4B")
    )
    title_fill = PatternFill(
        "solid", fgColor=_safe_hex_color(color_rules.get("report_title_fill"), "0F2533")
    )
    sub_fill = PatternFill(
        "solid", fgColor=_safe_hex_color(color_rules.get("report_sub_fill"), "DDEBF7")
    )
    filter_fill = PatternFill(
        "solid", fgColor=_safe_hex_color(color_rules.get("report_filter_fill"), "E2F0D9")
    )
    light_fill = PatternFill(
        "solid", fgColor=_safe_hex_color(color_rules.get("report_light_fill"), "F8FBFC")
    )
    card_fill = PatternFill(
        "solid", fgColor=_safe_hex_color(color_rules.get("report_card_fill"), "F4F7FA")
    )
    accent_fill = PatternFill(
        "solid", fgColor=_safe_hex_color(color_rules.get("report_accent_fill"), "D9EAD3")
    )
    report_border_color = _safe_hex_color(color_rules.get("report_border"), "D9D9D9")
    border = Border(
        left=Side(style="thin", color=report_border_color),
        right=Side(style="thin", color=report_border_color),
        top=Side(style="thin", color=report_border_color),
        bottom=Side(style="thin", color=report_border_color),
    )
    report_font_name = str(report_settings.get("report_font_family", "Arial")).strip() or "Arial"
    title_font = Font(
        name=report_font_name,
        size=16,
        bold=True,
        color=_safe_hex_color(color_rules.get("report_title_font"), "FFFFFF"),
    )
    header_font = Font(
        name=report_font_name,
        size=11,
        bold=True,
        color=_safe_hex_color(color_rules.get("report_header_font"), "FFFFFF"),
    )
    sub_header_font = Font(
        name=report_font_name,
        size=11,
        bold=True,
        color=_safe_hex_color(color_rules.get("report_data_font"), "1F1F1F"),
    )
    card_label_font = Font(
        name=report_font_name,
        size=10,
        bold=True,
        color=_safe_hex_color(color_rules.get("report_card_label_font"), "666666"),
    )
    card_value_font = Font(
        name=report_font_name,
        size=18,
        bold=True,
        color=_safe_hex_color(color_rules.get("report_card_value_font"), "1B3A4B"),
    )
    data_font = Font(
        name=report_font_name,
        size=10,
        color=_safe_hex_color(color_rules.get("report_data_font"), "1F1F1F"),
    )
    note_font = Font(
        name=report_font_name,
        size=10,
        italic=True,
        color=_safe_hex_color(color_rules.get("report_note_font"), "666666"),
    )
    wrap = Alignment(wrap_text=True, vertical="top")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.sheet_view.showGridLines = False
    for col_idx in range(1, 35):
        ws.column_dimensions[get_column_letter(col_idx)].width = 14
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 16
    ws.column_dimensions["F"].width = 16
    ws.column_dimensions["G"].width = 16
    ws.column_dimensions["H"].width = 16
    ws.column_dimensions["I"].width = 16
    ws.column_dimensions["J"].width = 16
    ws.column_dimensions["K"].width = 16
    ws.column_dimensions["L"].width = 16
    ws.column_dimensions["M"].width = 18
    ws.column_dimensions["N"].width = 16

    def style_range(start_row: int, end_row: int, start_col: int, end_col: int) -> None:
        for row in ws.iter_rows(
            min_row=start_row, max_row=end_row, min_col=start_col, max_col=end_col
        ):
            for cell in row:
                cell.border = border
                cell.alignment = wrap
                if not getattr(cell.font, "bold", False):
                    cell.font = data_font

    def write_block(
        start_row: int, start_col: int, title: str, headers: list[str], rows: list[list[object]]
    ) -> int:
        ws.cell(start_row, start_col).value = title
        ws.cell(start_row, start_col).font = sub_header_font
        ws.cell(start_row, start_col).fill = sub_fill
        header_row = start_row + 1
        for idx, header in enumerate(headers, start_col):
            cell = ws.cell(header_row, idx)
            cell.value = lean_raw_value(header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center
            cell.border = border
        if not rows:
            rows = [["No data", 0]]
        for r_offset, row_values in enumerate(rows, header_row + 1):
            for c_offset, value in enumerate(row_values, start_col):
                cell = ws.cell(r_offset, c_offset)
                cell.value = lean_raw_value(value) if isinstance(value, str) else value
                cell.font = data_font
                cell.alignment = wrap
                cell.border = border
                if r_offset % 2 == 0:
                    cell.fill = light_fill
        return header_row + len(rows)

    def add_chart(
        start_row: int, start_col: int, end_row: int, title: str, anchor: str, kind: str = "bar"
    ) -> None:
        if end_row <= start_row + 1:
            return
        if kind == "pie":
            chart = PieChart()
            data = Reference(ws, min_col=start_col + 1, min_row=start_row + 2, max_row=end_row)
            labels = Reference(ws, min_col=start_col, min_row=start_row + 2, max_row=end_row)
            chart.add_data(data, titles_from_data=False)
            chart.set_categories(labels)
        elif kind == "line":
            chart = LineChart()
            data = Reference(ws, min_col=start_col + 1, min_row=start_row + 1, max_row=end_row)
            labels = Reference(ws, min_col=start_col, min_row=start_row + 2, max_row=end_row)
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(labels)
        else:
            chart = BarChart()
            chart.barDir = "bar" if kind == "bar" else "col"
            data = Reference(ws, min_col=start_col + 1, min_row=start_row + 1, max_row=end_row)
            labels = Reference(ws, min_col=start_col, min_row=start_row + 2, max_row=end_row)
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(labels)
        chart.title = title
        chart.height = 7
        chart.width = 12
        ws.add_chart(chart, anchor)

    ws.merge_cells("A1:N1")
    ws["A1"] = "REPORT TASK - Incoming Documents Dashboard"
    ws["A1"].font = title_font
    ws["A1"].fill = title_fill
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28
    ws["A2"] = "Láº§n cáº­p nháº­t"
    ws["B2"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws["D2"] = "Dá»¯ liá»‡u nguá»“n"
    ws["E2"] = "Daily_Tasks + VB Ä‘Ã£ xá»­ lÃ½"
    for cell_ref in ("A2", "D2"):
        ws[cell_ref].font = sub_header_font
    for cell_ref in ("B2", "E2"):
        ws[cell_ref].font = data_font
    enabled_sources = []
    if bool(include_sources.get("daily_tasks", True)):
        enabled_sources.append("Daily_Tasks")
    if bool(include_sources.get("processed", True)):
        enabled_sources.append(processed_name)
    ws["E2"] = " + ".join(enabled_sources) if enabled_sources else "Khong chon nguon"

    source_col_index_map = {
        _normalize_text(name): idx + 1 for idx, name in enumerate(source_columns)
    }

    def source_col_letter(name: str) -> str:
        col_idx = source_col_index_map.get(_normalize_text(name), 0)
        return get_column_letter(col_idx) if col_idx else ""

    filter_rows = [
        ["NÄƒm ngÃ y Ä‘áº¿n", "Táº¥t cáº£"],
        ["HÃ¬nh thá»©c vÄƒn báº£n", "Táº¥t cáº£"],
        ["CÆ¡ quan ban hÃ nh", "Táº¥t cáº£"],
        ["NgÃ y Ä‘áº¿n - tá»«", ""],
        ["NgÃ y Ä‘áº¿n - Ä‘áº¿n", ""],
        ["Háº¡n xá»­ lÃ½ - tá»«", ""],
        ["Háº¡n xá»­ lÃ½ - Ä‘áº¿n", ""],
        ["Ná»™i dung trÃ­ch yáº¿u chá»©a", ""],
    ]
    filter_end = write_block(4, 1, "Bá»™ lá»c chÃ­nh", ["TrÆ°á»ng lá»c", "GiÃ¡ trá»‹ chá»n"], filter_rows)
    configured_filter_definitions = report_settings.get("filter_fields", [])
    if isinstance(configured_filter_definitions, list) and configured_filter_definitions:
        configured_filter_rows = []
        for item in configured_filter_definitions:
            if not isinstance(item, dict):
                continue
            label = str(item.get("label", "")).strip()
            if not label:
                continue
            configured_filter_rows.append([label, str(item.get("default", ""))])
        if configured_filter_rows:
            filter_rows = configured_filter_rows
            filter_end = write_block(
                4, 1, "Bo loc chinh", ["Truong loc", "Gia tri chon"], filter_rows
            )
    if not filter_rows:
        filter_rows = [["Filter", ""]]
    filter_row_definitions = []
    for idx, row_data in enumerate(filter_rows):
        raw_cfg = (
            configured_filter_definitions[idx]
            if isinstance(configured_filter_definitions, list)
            and idx < len(configured_filter_definitions)
            and isinstance(configured_filter_definitions[idx], dict)
            else {}
        )
        filter_row_definitions.append(
            {
                "label": str(raw_cfg.get("label", row_data[0])).strip(),
                "mode": str(raw_cfg.get("mode", "equals")).strip().lower() or "equals",
                "source_column": str(raw_cfg.get("source_column", "")).strip(),
                "default": str(raw_cfg.get("default", row_data[1])),
            }
        )
    for row_idx in range(6, filter_end + 1):
        ws.cell(row_idx, 2).fill = filter_fill
    ws["C5"] = "Ghi chÃº"
    ws["C5"].font = sub_header_font
    ws["C5"].fill = sub_fill
    ws["C5"].border = border
    ws["C6"] = "NgÃ y nháº­p dáº¡ng dd/mm/yyyy. TrÃ­ch yáº¿u lÃ  Ã´ tÃ¬m kiáº¿m chá»©a text."
    ws["C6"].font = note_font
    ws["C6"].alignment = wrap
    note_end_row = min(max(6, filter_end), 8)
    ws.merge_cells(start_row=6, start_column=3, end_row=note_end_row, end_column=4)

    chart_rows = [
        ["Chart cÆ¡ quan ban hÃ nh", "HIEN"],
        ["Chart hÃ¬nh thá»©c", "HIEN"],
        ["Chart ngÃ y Ä‘áº¿n", "HIEN"],
        ["Chart háº¡n xá»­ lÃ½", "HIEN"],
        ["Chart tráº¡ng thÃ¡i táº£i", "HIEN"],
    ]
    chart_control_end = write_block(4, 5, "TÃ¹y chá»n biá»ƒu Ä‘á»“", ["Biá»ƒu Ä‘á»“", "HIEN/AN"], chart_rows)
    chart_defaults = report_settings.get("chart_visibility_defaults", {})
    if isinstance(chart_defaults, dict):
        if chart_rows:
            chart_rows[0][1] = (
                "AN" if str(chart_defaults.get("agency", "HIEN")).upper() == "AN" else "HIEN"
            )
        if len(chart_rows) > 1:
            chart_rows[1][1] = (
                "AN"
                if str(chart_defaults.get("document_form", "HIEN")).upper() == "AN"
                else "HIEN"
            )
        if len(chart_rows) > 2:
            chart_rows[2][1] = (
                "AN"
                if str(chart_defaults.get("received_date", "HIEN")).upper() == "AN"
                else "HIEN"
            )
        if len(chart_rows) > 3:
            chart_rows[3][1] = (
                "AN"
                if str(chart_defaults.get("deadline_date", "HIEN")).upper() == "AN"
                else "HIEN"
            )
        if len(chart_rows) > 4:
            chart_rows[4][1] = (
                "AN"
                if str(chart_defaults.get("download_status", "HIEN")).upper() == "AN"
                else "HIEN"
            )
        chart_control_end = write_block(4, 5, "Chart control", ["Chart", "HIEN/AN"], chart_rows)
    for row_idx in range(6, chart_control_end + 1):
        ws.cell(row_idx, 6).fill = accent_fill

    helper_start_col = max(len(source_columns) + 3, 29)
    helper_col_idx = helper_start_col
    chart_helper_col = helper_start_col + 20
    helper_columns_used: set[int] = set()
    for idx, filter_cfg in enumerate(filter_row_definitions):
        row_num = 6 + idx
        filter_cfg["row_num"] = row_num
        if filter_cfg.get("mode") in {"date_from", "date_to"}:
            ws.cell(row_num, 2).number_format = "dd/mm/yyyy"
        if filter_cfg.get("mode") != "equals_dropdown":
            continue
        source_name = str(filter_cfg.get("source_column", "")).strip()
        values = ["Táº¥t cáº£"]
        if source_name and source_name in source_frame.columns:
            distinct_values = sorted(
                {text_value(v) for v in source_frame[source_name].tolist() if text_value(v)}
            )
            values.extend(distinct_values[:499])
        for helper_row_idx, value in enumerate(values[:500], 1):
            ws.cell(helper_row_idx, helper_col_idx).value = value
        helper_letter = get_column_letter(helper_col_idx)
        helper_columns_used.add(helper_col_idx)
        ws.column_dimensions[helper_letter].hidden = True
        filter_cfg["helper_all_ref"] = f"'{report_name}'!${helper_letter}$1"
        formula = f"'{report_name}'!${helper_letter}$1:${helper_letter}${max(1, min(len(values), 500))}"
        dv = DataValidation(type="list", formula1=formula, allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(ws.cell(row_num, 2))
        helper_col_idx += 1

    for helper_row_idx, value in enumerate(["HIEN", "AN"], 1):
        ws.cell(helper_row_idx, chart_helper_col).value = value
    chart_helper_letter = get_column_letter(chart_helper_col)
    helper_columns_used.add(chart_helper_col)
    ws.column_dimensions[chart_helper_letter].hidden = True
    dv_chart = DataValidation(
        type="list",
        formula1=f"'{report_name}'!${chart_helper_letter}$1:${chart_helper_letter}$2",
        allow_blank=False,
    )
    ws.add_data_validation(dv_chart)
    for row_idx in range(6, chart_control_end + 1):
        dv_chart.add(ws.cell(row_idx, 6))

    source_title_row = 58
    source_header_row = source_title_row + 1
    source_data_row = source_header_row + 1
    source_end = write_block(
        source_title_row,
        1,
        "Báº£ng dá»¯ liá»‡u nguá»“n cÃ³ AutoFilter",
        source_columns,
        source_rows,
    )
    source_last_col = get_column_letter(len(source_columns))
    source_ref = f"A{source_header_row}:{source_last_col}{source_end}"
    match_col_letter = source_col_letter("_Match") or source_last_col
    received_col_letter = source_col_letter("ngÃ y Ä‘áº¿n")
    deadline_col_letter = source_col_letter("háº¡n xá»­ lÃ½")
    agency_col_letter = source_col_letter("cÆ¡ quan ban hÃ nh")
    form_col_letter = source_col_letter("HÃ¬nh thá»©c")
    source_sheet_col_letter = source_col_letter("Nguá»“n sheet")
    summary_col_letter = source_col_letter("trÃ­ch yáº¿u")
    download_status_col_letter = source_col_letter("Download status")
    for row_idx in range(source_data_row, source_end + 1):
        formula_parts: list[str] = []
        for filter_cfg in filter_row_definitions:
            source_name = str(filter_cfg.get("source_column", "")).strip()
            source_letter = source_col_letter(source_name)
            if not source_letter:
                continue
            value_ref = f"$B${int(filter_cfg.get('row_num', 0) or 0)}"
            mode = str(filter_cfg.get("mode", "equals")).strip().lower()
            if mode == "equals_dropdown":
                all_ref = str(filter_cfg.get("helper_all_ref", "")).strip()
                formula_parts.append(
                    f"OR({value_ref}={all_ref},{source_letter}{row_idx}={value_ref})"
                    if all_ref
                    else f"OR({value_ref}=\"\",{source_letter}{row_idx}={value_ref})"
                )
            elif mode == "equals":
                formula_parts.append(f"OR({value_ref}=\"\",{source_letter}{row_idx}={value_ref})")
            elif mode == "date_from":
                formula_parts.append(f"OR({value_ref}=\"\",{source_letter}{row_idx}>={value_ref})")
            elif mode == "date_to":
                formula_parts.append(f"OR({value_ref}=\"\",{source_letter}{row_idx}<={value_ref})")
            elif mode == "contains":
                formula_parts.append(
                    f"OR({value_ref}=\"\",ISNUMBER(SEARCH({value_ref},{source_letter}{row_idx})))"
                )
        row_formula = "=AND(" + (",".join(formula_parts) if formula_parts else "TRUE") + ")"
        ws[f"{match_col_letter}{row_idx}"].value = row_formula
        if received_col_letter:
            ws[f"{received_col_letter}{row_idx}"].number_format = "dd/mm/yyyy"
        if deadline_col_letter:
            ws[f"{deadline_col_letter}{row_idx}"].number_format = "dd/mm/yyyy"
    report_table_added = False
    try:
        table = Table(displayName="ReportSourceTable", ref=source_ref)
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(table)
        report_table_added = True
    except Exception:
        pass
    if not report_table_added:
        ws.auto_filter.ref = source_ref

    data_end = max(source_data_row, source_end)
    match_range = f"${match_col_letter}${source_data_row}:${match_col_letter}${data_end}"
    agency_unique_formula = (
        f'=SUMPRODUCT(IFERROR(({match_range}=TRUE)*(${agency_col_letter}${source_data_row}:${agency_col_letter}${data_end}<>"")/'
        f"COUNTIFS(${agency_col_letter}${source_data_row}:${agency_col_letter}${data_end},${agency_col_letter}${source_data_row}:${agency_col_letter}${data_end},{match_range},TRUE),0))"
    )
    form_unique_formula = (
        f'=SUMPRODUCT(IFERROR(({match_range}=TRUE)*(${form_col_letter}${source_data_row}:${form_col_letter}${data_end}<>"")/'
        f"COUNTIFS(${form_col_letter}${source_data_row}:${form_col_letter}${data_end},${form_col_letter}${source_data_row}:${form_col_letter}${data_end},{match_range},TRUE),0))"
    )
    kpi_rows = [
        ("Tá»•ng vÄƒn báº£n", f"=COUNTIFS({match_range},TRUE)"),
        (
            "ÄÃ£ táº£i file",
            f'=COUNTIFS({match_range},TRUE,${download_status_col_letter}${source_data_row}:${download_status_col_letter}${data_end},"ÄÃ£ táº£i")',
        ),
        ("CÆ¡ quan", agency_unique_formula),
        ("HÃ¬nh thá»©c", form_unique_formula),
    ]

    card_positions = [("H", 4), ("J", 4), ("L", 4), ("H", 8)]
    for (label, formula), (col_letter, row_idx) in zip(kpi_rows, card_positions):
        c1 = ws[f"{col_letter}{row_idx}"]
        c2 = ws[f"{col_letter}{row_idx + 1}"]
        ws.merge_cells(
            start_row=row_idx,
            start_column=ws[col_letter + str(row_idx)].column,
            end_row=row_idx,
            end_column=ws[col_letter + str(row_idx)].column + 1,
        )
        ws.merge_cells(
            start_row=row_idx + 1,
            start_column=ws[col_letter + str(row_idx)].column,
            end_row=row_idx + 1,
            end_column=ws[col_letter + str(row_idx)].column + 1,
        )
        c1.value = label
        c2.value = formula
        c1.font = card_label_font
        c2.font = card_value_font
        c1.fill = card_fill
        c2.fill = card_fill
        c1.alignment = center
        c2.alignment = center
        for merged_row in range(row_idx, row_idx + 2):
            for merged_col in range(
                ws[col_letter + str(row_idx)].column, ws[col_letter + str(row_idx)].column + 2
            ):
                ws.cell(merged_row, merged_col).border = border

    agency_rows = [
        [
            value,
            f'=IF($F$6="HIEN",COUNTIFS({match_range},TRUE,${agency_col_letter}${source_data_row}:${agency_col_letter}${data_end},A{row_idx}),NA())',
        ]
        for row_idx, value in enumerate(top_values(report_df, "cÆ¡ quan ban hÃ nh", 10), 18)
    ]
    agency_end = write_block(16, 1, "Top cÆ¡ quan ban hÃ nh", ["CÆ¡ quan", "Sá»‘ lÆ°á»£ng"], agency_rows)
    add_chart(16, 1, agency_end, "CÆ¡ quan ban hÃ nh", "D16", "bar")

    form_rows = [
        [
            value,
            f'=IF($F$7="HIEN",COUNTIFS({match_range},TRUE,${form_col_letter}${source_data_row}:${form_col_letter}${data_end},H{row_idx}),NA())',
        ]
        for row_idx, value in enumerate(top_values(report_df, "HÃ¬nh thá»©c", 8), 18)
    ]
    form_end = write_block(16, 8, "HÃ¬nh thá»©c vÄƒn báº£n", ["HÃ¬nh thá»©c", "Sá»‘ lÆ°á»£ng"], form_rows)
    add_chart(16, 8, form_end, "HÃ¬nh thá»©c vÄƒn báº£n", "K16", "pie")

    received_rows = [
        [
            value,
            f'=IF($F$8="HIEN",COUNTIFS({match_range},TRUE,${received_col_letter}${source_data_row}:${received_col_letter}${data_end},">="&DATEVALUE(A{row_idx}&"-01"),${received_col_letter}${source_data_row}:${received_col_letter}${data_end},"<"&EDATE(DATEVALUE(A{row_idx}&"-01"),1)),NA())',
        ]
        for row_idx, value in enumerate(
            [r[0] for r in date_counts(report_df, "ngÃ y Ä‘áº¿n", "month")[:12]], 36
        )
    ]
    received_end = write_block(34, 1, "NgÃ y Ä‘áº¿n theo thÃ¡ng", ["ThÃ¡ng", "Sá»‘ lÆ°á»£ng"], received_rows)
    add_chart(34, 1, received_end, "NgÃ y Ä‘áº¿n", "D34", "line")

    deadline_rows = [
        [
            value,
            f'=IF($F$9="HIEN",COUNTIFS({match_range},TRUE,${deadline_col_letter}${source_data_row}:${deadline_col_letter}${data_end},">="&DATEVALUE(H{row_idx}&"-01"),${deadline_col_letter}${source_data_row}:${deadline_col_letter}${data_end},"<"&EDATE(DATEVALUE(H{row_idx}&"-01"),1)),NA())',
        ]
        for row_idx, value in enumerate(
            [r[0] for r in date_counts(report_df, "háº¡n xá»­ lÃ½", "month")[:12]], 36
        )
    ]
    deadline_end = write_block(34, 8, "Háº¡n xá»­ lÃ½ theo thÃ¡ng", ["ThÃ¡ng", "Sá»‘ lÆ°á»£ng"], deadline_rows)
    add_chart(34, 8, deadline_end, "Háº¡n xá»­ lÃ½", "K34", "column")

    status_rows = [
        [
            value,
            f'=IF($F$10="HIEN",COUNTIFS({match_range},TRUE,${download_status_col_letter}${source_data_row}:${download_status_col_letter}${data_end},A{row_idx}),NA())',
        ]
        for row_idx, value in enumerate(top_values(report_df, "Download status", 6), 52)
    ]
    status_end = write_block(50, 1, "Tráº¡ng thÃ¡i download", ["Tráº¡ng thÃ¡i", "Sá»‘ lÆ°á»£ng"], status_rows)
    add_chart(50, 1, status_end, "Tráº¡ng thÃ¡i táº£i há»“ sÆ¡", "D50", "column")

    style_range(4, max(ws.max_row, source_end), 1, min(ws.max_column, 32))
    for col_idx in sorted({15, 16, 17, *helper_columns_used}):
        ws.column_dimensions[get_column_letter(col_idx)].hidden = True
    _apply_excel_readability_defaults(
        ws,
        header_rows={1, 5, 17, 35, 51, source_header_row},
    )
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            if cell.value in (None, ""):
                continue
            current_name = str(getattr(cell.font, "name", "") or "")
            if not current_name or current_name.lower() == "calibri":
                cell.font = cell.font.copy(name=report_font_name)
    ws.freeze_panes = None


def _priority_rank(row: dict) -> int:
    color_label = _classify_portal_color(
        row.get("portal_color_raw", ""),
        row.get("portal_row_color", ""),
        row.get("portal_cell_color", ""),
        row.get("portal_color_class", ""),
        row.get("portal_row_class", ""),
        row.get("portal_row_background_color", ""),
        row.get("portal_cell_background_color", ""),
    )
    if color_label == "Äá»":
        return 0
    blob = " ".join(
        _clean_cell_text(row.get(key, ""))
        for key in [
            "hinh_thuc_col",
            "han_xu_ly_col",
            "trich_yeu_col",
            "so_ky_hieu_col",
            "ngay_van_ban_col",
            "download_path",
            "don_vi_ban_hanh_col",
            "han_xu_ly_color_raw",
            "portal_deadline_color_raw",
            "portal_color_raw",
            "portal_color_label",
        ]
    ).lower()
    blob = unicodedata.normalize("NFKD", blob)
    blob = "".join(ch for ch in blob if not unicodedata.combining(ch))
    urgent_terms = ["hoa toc", "hoatoc", "thuong khan", "thuongkhan", "khan", "khan cap"]
    return 0 if any(term in blob for term in urgent_terms) else 1


_DUPLICATE_SOURCE_FIELDS = (
    "so_den",
    "hinh_thuc_col",
    "so_ky_hieu_col",
    "trich_yeu_col",
    "don_vi_ban_hanh_col",
)
_DUPLICATE_VISIBLE_FIELDS = (
    "Số đến",
    "Hình thức",
    "ký hiệu",
    "trích yếu",
    "cơ quan ban hành",
)
_DAILY_TASK_SUMMARY_ROWS = 0
_DAILY_TASK_HEADER_MARKERS = {"stt", "soden", "hinhthuc", "kyhieu", "trichyeu"}

_ROLE_CODE_VALUES = {
    "xlc",
    "xlp",
    "ph",
    "phoi hop",
    "phoihop",
    "chu tri",
    "chutri",
    "xu ly chinh",
    "xulychinh",
}

_DOCUMENT_FORM_VALUES = {
    "bao cao",
    "bien ban",
    "chi thi",
    "cong dien",
    "cong van",
    "de an",
    "de nghi",
    "don",
    "du thao",
    "giay bao",
    "giay chung nhan",
    "giay moi",
    "giay phep",
    "huong dan",
    "ke hoach",
    "kien nghi",
    "nghi dinh",
    "nghi quyet",
    "phieu chuyen",
    "phan anh",
    "quyet dinh",
    "quy che",
    "quy dinh",
    "thong bao",
    "thong tu",
    "to trinh",
    "van ban",
}

_DOCUMENT_FORM_DISPLAY = {
    "bao cao": "BÃ¡o cÃ¡o",
    "bien ban": "BiÃªn báº£n",
    "chi thi": "Chá»‰ thá»‹",
    "cong dien": "CÃ´ng Ä‘iá»‡n",
    "cong van": "CÃ´ng vÄƒn",
    "de an": "Äá» Ã¡n",
    "de nghi": "Äá» nghá»‹",
    "don": "ÄÆ¡n",
    "du thao": "Dá»± tháº£o",
    "giay bao": "Giáº¥y bÃ¡o",
    "giay chung nhan": "Giáº¥y chá»©ng nháº­n",
    "giay moi": "Giáº¥y má»i",
    "giay phep": "Giáº¥y phÃ©p",
    "huong dan": "HÆ°á»›ng dáº«n",
    "ke hoach": "Káº¿ hoáº¡ch",
    "kien nghi": "Kiáº¿n nghá»‹",
    "nghi dinh": "Nghá»‹ Ä‘á»‹nh",
    "nghi quyet": "Nghá»‹ quyáº¿t",
    "phan anh": "Pháº£n Ã¡nh",
    "phieu chuyen": "Phiáº¿u chuyá»ƒn",
    "quyet dinh": "Quyáº¿t Ä‘á»‹nh",
    "quy che": "Quy cháº¿",
    "quy dinh": "Quy Ä‘á»‹nh",
    "thong bao": "ThÃ´ng bÃ¡o",
    "thong tu": "ThÃ´ng tÆ°",
    "to trinh": "Tá» trÃ¬nh",
    "van ban": "VÄƒn báº£n",
}

_DOCUMENT_FORM_CODE_PREFIXES = (
    ("pakn", "Pháº£n Ã¡nh, kiáº¿n nghá»‹"),
    ("gtt", "Giáº¥y triá»‡u táº­p"),
    ("gcn", "Giáº¥y chá»©ng nháº­n"),
    ("ttr", "Tá» trÃ¬nh"),
    ("qd", "Quyáº¿t Ä‘á»‹nh"),
    ("qÄ‘", "Quyáº¿t Ä‘á»‹nh"),
    ("tb", "ThÃ´ng bÃ¡o"),
    ("cv", "CÃ´ng vÄƒn"),
    ("bc", "BÃ¡o cÃ¡o"),
    ("gm", "Giáº¥y má»i"),
    ("gp", "Giáº¥y phÃ©p"),
    ("kh", "Káº¿ hoáº¡ch"),
    ("hd", "HÆ°á»›ng dáº«n"),
    ("bb", "BiÃªn báº£n"),
    ("ct", "Chá»‰ thá»‹"),
    ("cd", "CÃ´ng Ä‘iá»‡n"),
    ("nq", "Nghá»‹ quyáº¿t"),
    ("tt", "ThÃ´ng tÆ°"),
    ("pc", "Phiáº¿u chuyá»ƒn"),
    ("pa", "Pháº£n Ã¡nh, kiáº¿n nghá»‹"),
    ("kn", "Pháº£n Ã¡nh, kiáº¿n nghá»‹"),
)


def _document_form_from_text(value: object) -> str:
    text = _clean_cell_text(value)
    if not text or len(text) > 120:
        return ""
    normalized = _normalize_text(text)
    if not normalized or normalized in _ROLE_CODE_VALUES:
        return ""
    ordered_forms = sorted(_DOCUMENT_FORM_VALUES, key=len, reverse=True)
    for form_norm in ordered_forms:
        compact = _normalize_text(form_norm)
        if normalized == compact:
            return text
    for form_norm in ordered_forms:
        if form_norm == "van ban":
            continue
        compact = _normalize_text(form_norm)
        if len(text) <= 40 and (normalized.startswith(compact) or normalized.endswith(compact)):
            return _DOCUMENT_FORM_DISPLAY.get(form_norm, form_norm.title())
    return ""


def _document_form_from_symbol(value: object) -> str:
    text = _clean_cell_text(value).lower()
    if not text:
        return ""
    normalized = unicodedata.normalize("NFKD", text)
    normalized = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    normalized = normalized.replace("Ä‘", "d")
    tokens = [tok for tok in re.split(r"[^a-z0-9]+", normalized) if tok]
    for token in tokens:
        for prefix, display in _DOCUMENT_FORM_CODE_PREFIXES:
            prefix_norm = _normalize_text(prefix)
            if token == prefix_norm or token.startswith(prefix_norm):
                return display
    return ""


def _document_form_from_summary(value: object) -> str:
    text = _clean_cell_text(value)
    if not text:
        return ""
    normalized = _normalize_text(text)
    phrase_map = (
        (("phan anh", "kien nghi", "khieu nai", "to cao"), "Pháº£n Ã¡nh, kiáº¿n nghá»‹"),
        (("mao danh", "lay thong tin", "láº¥y thÃ´ng tin"), "Pháº£n Ã¡nh, kiáº¿n nghá»‹"),
        (("quyet dinh",), "Quyáº¿t Ä‘á»‹nh"),
        (("thong bao",), "ThÃ´ng bÃ¡o"),
        (("cong van",), "CÃ´ng vÄƒn"),
        (("de nghi", "v/v", "ve viec", "thu hoi"), "CÃ´ng vÄƒn"),
        (("giay trieu tap",), "Giáº¥y triá»‡u táº­p"),
        (("giay moi",), "Giáº¥y má»i"),
        (("bao cao",), "BÃ¡o cÃ¡o"),
        (("ke hoach",), "Káº¿ hoáº¡ch"),
        (("to trinh",), "Tá» trÃ¬nh"),
    )
    padded = f" {normalized} "
    for phrases, display in phrase_map:
        for phrase in phrases:
            phrase_norm = _normalize_text(phrase)
            if phrase_norm and phrase_norm in padded:
                return display
    direct = _document_form_from_text(text)
    if direct:
        return direct
    return ""


def infer_document_form_from_record(row_data: dict) -> str:
    """Return a safe document form without ever accepting role codes like XLC/XLP."""
    for key in (
        "hinh_thuc_col",
        "hinh_thuc",
        "loai_van_ban",
        "loaivanban",
        "HÃ¬nh thá»©c",
        "Loáº¡i vÄƒn báº£n",
    ):
        value = row_data.get(key, "")
        if _looks_like_role_code(value):
            continue
        document_form = _document_form_from_text(value)
        if document_form:
            return document_form

    document_form = _document_form_from_symbol(
        row_data.get("so_ky_hieu_col")
        or row_data.get("kÃ½ hiá»‡u")
        or row_data.get("Sá»‘ kÃ½ hiá»‡u")
        or row_data.get("so_ky_hieu")
    )
    if document_form:
        return document_form

    document_form = _document_form_from_summary(
        row_data.get("trich_yeu_col")
        or row_data.get("trÃ­ch yáº¿u")
        or row_data.get("TrÃ­ch yáº¿u")
        or row_data.get("trich_yeu")
    )
    if document_form:
        return document_form

    return ""


def _looks_like_role_code(value: object) -> bool:
    normalized = _normalize_text(value)
    return normalized in _ROLE_CODE_VALUES


def _looks_like_document_form(value: object) -> bool:
    text = _clean_cell_text(value)
    if re.search(r"\d{1,2}[/-]\d{1,2}[/-]\d{2,4}", text):
        return False
    if re.search(r"\d+\s*/\s*[A-Z0-9-]+", text, re.IGNORECASE):
        return False
    return bool(_document_form_from_text(text))


def _extract_document_form_from_raw_cells(row_data: dict) -> str:
    candidates: list[tuple[int, str]] = []
    for key, value in row_data.items():
        match = re.fullmatch(r"col_(\d+)", str(key))
        if not match:
            continue
        text = _clean_cell_text(value)
        document_form = _document_form_from_text(text)
        if document_form:
            candidates.append((int(match.group(1)), document_form))
    if not candidates:
        return ""
    candidates.sort(key=lambda item: item[0])
    return candidates[0][1]


def _scan_excel_header_row(ws, max_row: int = 80) -> int:
    for row_idx, row in enumerate(
        ws.iter_rows(min_row=1, max_row=max_row, values_only=True), start=1
    ):
        normalized = {_normalize_text(value) for value in row if _clean_cell_text(value)}
        if len(_DAILY_TASK_HEADER_MARKERS.intersection(normalized)) >= 4:
            return row_idx
    return 1


def read_excel_sheet_with_header_scan(
    file_path: str, sheet_name: str = "Daily_Tasks"
) -> pd.DataFrame:
    """Read task sheets even when summary rows sit above the real header."""
    header_row_idx = 0
    workbook = None
    try:
        workbook = openpyxl.load_workbook(file_path, read_only=False, data_only=False)
        if sheet_name not in workbook.sheetnames:
            workbook.close()
            return pd.read_excel(file_path, sheet_name=sheet_name, engine="openpyxl")
        ws = workbook[sheet_name]
        header_row_num = _scan_excel_header_row(ws)
        header_row_idx = max(0, header_row_num - 1)
        header_values = [
            _clean_cell_text(ws.cell(header_row_num, col_idx).value)
            for col_idx in range(1, ws.max_column + 1)
        ]
        header_norms = [_normalize_text(value) for value in header_values]
        shadow_targets = {
            _normalize_text("__full_internal_tracelog"),
            _normalize_text("__full_internal_van_ban_tra_loi"),
            _normalize_text("__full_internal_ly_do_ket_thuc_van_ban"),
            _normalize_text("__full_internal_tra_lai_vb"),
            _normalize_text("__full_internal_chuyen_xu_ly"),
            _normalize_text("__full_internal_record_id"),
        }

        def _looks_compact_preview_text(value: object) -> bool:
            text = _clean_cell_text(value)
            if not text:
                return False
            compact = text.replace("\r", "").replace("\n", " ").strip()
            if len(compact) <= 4:
                return False
            return compact.endswith("...") or compact.endswith("…")

        def _cell_to_ingest_value(cell, header_text: str) -> object:
            raw_value = cell.value
            norm_header = _normalize_text(header_text)
            if isinstance(raw_value, str):
                formula_text = raw_value.lstrip()
                if formula_text.startswith("=") and "HYPERLINK(" in formula_text.upper():
                    return raw_value
            if norm_header in {
                _normalize_text("file download"),
                _normalize_text("download_path"),
                _normalize_text("Đường dẫn file lưu"),
            }:
                hyperlink_target = getattr(getattr(cell, "hyperlink", None), "target", None)
                if hyperlink_target:
                    safe_target = str(hyperlink_target).replace('"', '""')
                    return f'=HYPERLINK("{safe_target}", "Mở File")'
            comment_text = _clean_cell_text(cell.comment.text if cell.comment else "")
            if comment_text:
                if norm_header in shadow_targets:
                    return comment_text
                if _looks_compact_preview_text(raw_value) or len(comment_text) > len(
                    _clean_cell_text(raw_value)
                ):
                    return comment_text
            return raw_value

        approx_total = max(0, int(ws.max_row or 0) - header_row_num)
        rows: list[list[object]] = []
        for row_index, row_cells in enumerate(
            ws.iter_rows(min_row=header_row_num + 1, max_col=len(header_values)), start=1
        ):
            if row_index == 1 or row_index % 50 == 0 or (approx_total and row_index == approx_total):
                progress_detail = (
                    f"{os.path.basename(file_path)} | sheet={sheet_name} | row {row_index}/{approx_total or '?'}"
                )
                _check_soft_stop_requested_from_env(
                    phase=f"Excel read {sheet_name}",
                    detail=progress_detail,
                    current=row_index,
                    total=approx_total or None,
                )
                try:
                    update_status_context(
                        stage="Xuat file / Export",
                        current=row_index,
                        total=approx_total or None,
                        summary=f"Dang nap sheet cu {row_index}/{approx_total or '?'} | Loading old sheet",
                        detail=progress_detail,
                        level="INFO",
                        extras={
                            "last_result": "Reading old Excel sheet",
                            "last_output": os.path.basename(file_path),
                        },
                    )
                except Exception:
                    pass
            row_values = [
                _cell_to_ingest_value(cell, header_values[col_idx - 1] if col_idx - 1 < len(header_values) else "")
                for col_idx, cell in enumerate(row_cells, start=1)
            ]
            if all(value in (None, "") for value in row_values):
                continue
            rows.append(list(row_values))
        workbook.close()
        workbook = None
        return pd.DataFrame(rows, columns=header_values)
    except STCSoftStopRequested:
        if workbook is not None:
            try:
                workbook.close()
            except Exception:
                pass
        raise
    except Exception:
        if workbook is not None:
            try:
                workbook.close()
            except Exception:
                pass
        header_row_idx = 0
    return pd.read_excel(
        file_path,
        sheet_name=sheet_name,
        engine="openpyxl",
        header=header_row_idx,
    )


def _top_count_rows(df: pd.DataFrame, column: str, limit: int = 10) -> list[tuple[str, int]]:
    if column not in df.columns or df.empty:
        return []
    counts = df[column].fillna("").map(_clean_cell_text).replace("", pd.NA).dropna().value_counts()
    if counts.empty:
        return []
    top_limit = max(limit - 1, 1)
    rows = [(str(label), int(count)) for label, count in counts.head(top_limit).items()]
    remaining = int(counts.iloc[top_limit:].sum()) if len(counts) > top_limit else 0
    if remaining:
        rows.append(("KhÃ¡c", remaining))
    return rows[:limit]


def _unique_nonempty_count(df: pd.DataFrame, column: str) -> int:
    if column not in df.columns or df.empty:
        return 0
    values = df[column].fillna("").map(_clean_cell_text).replace("", pd.NA).dropna()
    return int(values.nunique())


def _excel_style_snapshot(cell) -> dict:
    return {
        "font": copy(cell.font),
        "fill": copy(cell.fill),
        "border": copy(cell.border),
        "alignment": copy(cell.alignment),
        "protection": copy(cell.protection),
        "number_format": cell.number_format,
    }


def _apply_excel_style_snapshot(cell, style: dict) -> None:
    if not style:
        return
    cell.font = copy(style["font"])
    cell.fill = copy(style["fill"])
    cell.border = copy(style["border"])
    cell.alignment = copy(style["alignment"])
    cell.protection = copy(style["protection"])
    cell.number_format = style["number_format"]


def _excel_formula_path_or_blank(value: object) -> str:
    text = _clean_cell_text(value)
    if not text:
        return ""
    match = re.search(r'HYPERLINK\("([^"]+)"', text, re.IGNORECASE)
    if match:
        return os.path.abspath(os.path.expanduser(os.path.expandvars(match.group(1))))
    text = text.strip().strip('"')
    if text.lower().startswith("file:///"):
        text = text[8:]
    if re.match(r"^[A-Za-z]:[\\/]", text) or text.startswith("\\\\"):
        return os.path.abspath(os.path.expanduser(os.path.expandvars(text)))
    return ""


def _excel_hyperlink_formula_from_path(path: object, label: str = "Mở File") -> str:
    resolved = _excel_formula_path_or_blank(path)
    if not resolved or not os.path.exists(resolved):
        return ""
    safe_path = resolved.replace('"', '""')
    safe_label = str(label or "Mở File").replace('"', '""')
    return f'=HYPERLINK("{safe_path}", "{safe_label}")'


def _allow_symbol_only_manifest_key(symbol: object) -> bool:
    symbol_text = _clean_cell_text(symbol)
    symbol_norm = _normalize_text(symbol_text)
    if not symbol_norm or re.fullmatch(r"0+", symbol_norm):
        return False
    if canonical_agency_from_symbol(symbol_text):
        return True
    return bool(re.search(r"[a-z]", symbol_norm))


def _manifest_lookup_key_candidates(
    *,
    so_den: object = "",
    so_ky_hieu: object = "",
    agency: object = "",
    record_id: object = "",
) -> list[str]:
    so_den_norm = _normalize_text(so_den)
    symbol_norm = _normalize_text(so_ky_hieu)
    agency_norm = _normalize_text(agency)
    record_norm = _normalize_text(record_id)
    keys: list[str] = []

    if so_den_norm and symbol_norm:
        if agency_norm:
            keys.append("|".join((so_den_norm, symbol_norm, agency_norm)))
        keys.append("|".join((so_den_norm, symbol_norm, "")))
    elif symbol_norm:
        if agency_norm:
            keys.append("|".join(("", symbol_norm, agency_norm)))
        if _allow_symbol_only_manifest_key(so_ky_hieu):
            keys.append("|".join(("", symbol_norm, "")))
    if record_norm and not (so_den_norm and symbol_norm):
        keys.append("|".join((record_norm, "", "")))

    deduped: list[str] = []
    seen: set[str] = set()
    for key in keys:
        if not key or key == "||" or key in seen:
            continue
        seen.add(key)
        deduped.append(key)
    return deduped


def _iter_download_manifest_paths_from_excel(file_path: str) -> list[str]:
    excel_abs = os.path.abspath(file_path)
    new_portal_root = os.path.dirname(os.path.dirname(excel_abs))
    if not os.path.isdir(new_portal_root):
        return []
    manifest_paths: list[str] = []
    try:
        for name in os.listdir(new_portal_root):
            if not str(name).upper().startswith("VBDEN_"):
                continue
            candidate_root = os.path.join(new_portal_root, name)
            if not os.path.isdir(candidate_root):
                continue
            for dirpath, _, filenames in os.walk(candidate_root):
                if "_download_manifest.json" in filenames:
                    manifest_paths.append(os.path.join(dirpath, "_download_manifest.json"))
        manifest_paths.sort()
    except Exception:
        return []
    return manifest_paths


def _build_download_manifest_index_for_excel(file_path: str) -> dict[str, str]:
    manifest_index: dict[str, tuple[float, str]] = {}
    for manifest_path in _iter_download_manifest_paths_from_excel(file_path):
        try:
            with open(manifest_path, "r", encoding="utf-8-sig", errors="ignore") as fh:
                payload = json.load(fh)
        except Exception:
            continue
        if not isinstance(payload, dict):
            continue
        file_formula = _excel_hyperlink_formula_from_path(
            payload.get("file_path") or payload.get("bundle_file_path") or ""
        )
        if not file_formula:
            continue
        mtime = os.path.getmtime(manifest_path)
        key_candidates = _manifest_lookup_key_candidates(
            so_den=payload.get("so_den", ""),
            so_ky_hieu=payload.get("so_ky_hieu", ""),
            agency=payload.get("agency", ""),
            record_id=payload.get("record_id", ""),
        )
        for key in key_candidates:
            existing = manifest_index.get(key)
            if existing and existing[0] >= mtime:
                continue
            manifest_index[key] = (mtime, file_formula)
    return {key: value for key, (_, value) in manifest_index.items()}


def _build_download_manifest_payload_index_for_excel(file_path: str) -> dict[str, dict]:
    payload_index: dict[str, tuple[float, dict]] = {}
    for manifest_path in _iter_download_manifest_paths_from_excel(file_path):
        try:
            with open(manifest_path, "r", encoding="utf-8-sig", errors="ignore") as fh:
                payload = json.load(fh)
        except Exception:
            continue
        if not isinstance(payload, dict):
            continue
        cleaned_payload = dict(payload)
        for key in ("record_id", "so_den", "so_ky_hieu", "trich_yeu", "agency", "created_at"):
            cleaned_payload[key] = _clean_cell_text(cleaned_payload.get(key, ""))
        mtime = os.path.getmtime(manifest_path)
        key_candidates = _manifest_lookup_key_candidates(
            so_den=cleaned_payload.get("so_den", ""),
            so_ky_hieu=cleaned_payload.get("so_ky_hieu", ""),
            agency=cleaned_payload.get("agency", ""),
            record_id=cleaned_payload.get("record_id", ""),
        )
        for key in key_candidates:
            existing = payload_index.get(key)
            if existing and existing[0] >= mtime:
                continue
            payload_index[key] = (mtime, dict(cleaned_payload))
    return {key: value for key, (_, value) in payload_index.items()}


def _repair_business_fields_from_manifests(df: pd.DataFrame, file_path: str) -> pd.DataFrame:
    if df is None or df.empty:
        return df
    payload_index = _build_download_manifest_payload_index_for_excel(file_path)
    if not payload_index:
        return df

    def _row_manifest_keys(row_data: dict) -> list[str]:
        so_den = _clean_cell_text(
            _row_value_by_key(row_data, "Số đến", "")
            or _row_value_by_key(row_data, "so_den", "")
            or _row_value_by_key(row_data, "so_den_col", "")
        )
        so_ky_hieu = _clean_cell_text(
            _row_value_by_key(row_data, "ký hiệu", "")
            or _row_value_by_key(row_data, "so_ky_hieu_col", "")
            or _row_value_by_key(row_data, "so_ky_hieu", "")
            or _row_value_by_key(row_data, "Số ký hiệu", "")
        )
        agency = _clean_cell_text(
            _row_value_by_key(row_data, "cơ quan ban hành", "")
            or _row_value_by_key(row_data, "don_vi_ban_hanh_col", "")
            or _row_value_by_key(row_data, "Cơ quan ban hành", "")
        )
        record_id = _clean_cell_text(
            _row_value_by_key(row_data, "Record ID", "")
            or _row_value_by_key(row_data, "Record_ID", "")
        )
        return _manifest_lookup_key_candidates(
            so_den=so_den,
            so_ky_hieu=so_ky_hieu,
            agency=agency,
            record_id=record_id,
        )

    repaired_rows: list[dict] = []
    recovered_count = 0
    for _, row in df.iterrows():
        row_dict = row.to_dict()
        manifest_payload = {}
        for key in _row_manifest_keys(row_dict):
            manifest_payload = payload_index.get(key, {})
            if manifest_payload:
                break
        if manifest_payload:
            row_recovered = False
            field_mapping = {
                "Số đến": "so_den",
                "ký hiệu": "so_ky_hieu",
                "trích yếu": "trich_yeu",
                "cơ quan ban hành": "agency",
            }
            for display_col, manifest_key in field_mapping.items():
                current_value = _clean_cell_text(_row_value_by_key(row_dict, display_col, ""))
                manifest_value = _clean_cell_text(manifest_payload.get(manifest_key, ""))
                if not current_value and manifest_value:
                    row_dict[display_col] = manifest_value
                    row_recovered = True
            if not _clean_cell_text(_row_value_by_key(row_dict, "Record ID", "")):
                manifest_record_id = _clean_cell_text(manifest_payload.get("record_id", ""))
                if manifest_record_id:
                    row_dict["Record ID"] = manifest_record_id
                    row_recovered = True
            if not _clean_cell_text(_row_value_by_key(row_dict, "Hình thức", "")):
                inferred_form = infer_document_form_from_record(row_dict)
                if inferred_form:
                    row_dict["Hình thức"] = inferred_form
                    row_recovered = True
            if row_recovered:
                recovered_count += 1
        repaired_rows.append(row_dict)
    if recovered_count:
        logger.info(
            "[ExcelExport] manifest business-field recovery path=%s rows=%s",
            file_path,
            recovered_count,
        )
    return pd.DataFrame(repaired_rows, columns=df.columns)


def _build_historical_excel_business_index(file_path: str) -> dict[str, dict[str, dict]]:
    current_abs = os.path.abspath(file_path)
    excel_dir = os.path.dirname(current_abs)
    if not os.path.isdir(excel_dir):
        return {"by_trid": {}, "by_record": {}}

    candidate_paths: list[str] = []
    try:
        for name in os.listdir(excel_dir):
            candidate = os.path.join(excel_dir, name)
            if candidate == current_abs:
                continue
            if not name.lower().endswith(".xlsx"):
                continue
            if name.startswith("~$"):
                continue
            if os.path.isfile(candidate):
                candidate_paths.append(candidate)
    except Exception:
        return {"by_trid": {}, "by_record": {}}

    candidate_paths.sort(key=lambda path: os.path.getmtime(path), reverse=True)
    by_trid: dict[str, dict] = {}
    by_record: dict[str, dict] = {}
    for candidate in candidate_paths:
        try:
            df_hist = read_excel_sheet_with_header_scan(candidate, sheet_name="Daily_Tasks")
            df_hist = df_hist.rename(
                columns=lambda col: _canonical_excel_column_name(col) or _clean_cell_text(col)
            )
            df_hist = _collapse_duplicate_excel_columns(df_hist)
        except Exception:
            continue
        for _, row in df_hist.iterrows():
            row_dict = row.to_dict()
            so_den = _pick_first(row_dict, "Số đến", "so_den", "so_den_col", default="")
            so_ky_hieu = _pick_first(
                row_dict,
                "ký hiệu",
                "so_ky_hieu_col",
                "so_ky_hieu",
                "Số ký hiệu",
                default="",
            )
            trich_yeu = _pick_first(row_dict, "trích yếu", "trich_yeu_col", default="")
            agency = _pick_first(
                row_dict,
                "cơ quan ban hành",
                "don_vi_ban_hanh_col",
                "Cơ quan ban hành",
                default="",
            )
            if not any((so_den, so_ky_hieu, trich_yeu, agency)):
                continue
            payload = {
                "Số đến": so_den,
                "Hình thức": _pick_first(row_dict, "Hình thức", "hinh_thuc_col", default=""),
                "ký hiệu": so_ky_hieu,
                "trích yếu": trich_yeu,
                "cơ quan ban hành": agency,
                "ngày đến": _pick_first(row_dict, "ngày đến", "ngay_den_col", default=""),
            }
            tridrecord = _clean_cell_text(_row_value_by_key(row_dict, "tridrecord", ""))
            if tridrecord and tridrecord not in by_trid:
                by_trid[tridrecord] = payload
            record_id = _clean_cell_text(_row_value_by_key(row_dict, "Record ID", ""))
            if record_id and record_id not in by_record:
                by_record[record_id] = payload
    return {"by_trid": by_trid, "by_record": by_record}


def _repair_business_fields_from_excel_history(df: pd.DataFrame, file_path: str) -> pd.DataFrame:
    if df is None or df.empty:
        return df
    history_index = _build_historical_excel_business_index(file_path)
    by_trid = history_index.get("by_trid", {})
    by_record = history_index.get("by_record", {})
    if not by_trid and not by_record:
        return df

    repaired_rows: list[dict] = []
    recovered_count = 0
    for _, row in df.iterrows():
        row_dict = row.to_dict()
        has_business_fields = bool(
            _pick_first(row_dict, "Số đến", "so_den", "so_den_col", default="")
            and _pick_first(
                row_dict,
                "ký hiệu",
                "so_ky_hieu_col",
                "so_ky_hieu",
                "Số ký hiệu",
                default="",
            )
        )
        if not has_business_fields:
            tridrecord = _clean_cell_text(_row_value_by_key(row_dict, "tridrecord", ""))
            record_id = _clean_cell_text(_row_value_by_key(row_dict, "Record ID", ""))
            historical_payload = by_trid.get(tridrecord) or by_record.get(record_id) or {}
            if historical_payload:
                row_recovered = False
                for display_col, historical_value in historical_payload.items():
                    current_value = _clean_cell_text(_row_value_by_key(row_dict, display_col, ""))
                    if not current_value and _clean_cell_text(historical_value):
                        row_dict[display_col] = historical_value
                        row_recovered = True
                if row_recovered:
                    recovered_count += 1
        repaired_rows.append(row_dict)
    if recovered_count:
        logger.info(
            "[ExcelExport] historical business-field recovery path=%s rows=%s",
            file_path,
            recovered_count,
        )
    return pd.DataFrame(repaired_rows, columns=df.columns)


def _repair_download_columns_from_manifests(df: pd.DataFrame, file_path: str) -> pd.DataFrame:
    if df is None or df.empty:
        return df
    manifest_index = _build_download_manifest_index_for_excel(file_path)
    if not manifest_index:
        return df

    def _row_key(row_data: dict, so_den: str, so_ky_hieu: str, agency: str) -> list[str]:
        record_id = _clean_cell_text(row_data.get("Record ID", row_data.get("Record_ID", "")))
        return _manifest_lookup_key_candidates(
            so_den=so_den,
            so_ky_hieu=so_ky_hieu,
            agency=agency,
            record_id=record_id,
        )

    repaired_rows: list[dict] = []
    for _, row in df.iterrows():
        row_dict = row.to_dict()
        current_formula = _excel_hyperlink_formula_from_path(
            row_dict.get("download_path", row_dict.get("file download", ""))
        )
        if current_formula:
            row_dict["download_path"] = current_formula
            row_dict["file download"] = current_formula
            repaired_rows.append(row_dict)
            continue
        visible_label = _normalize_text(row_dict.get("file download", ""))
        should_attempt = not current_formula and (
            not _clean_cell_text(row_dict.get("download_path", ""))
            or visible_label in {_normalize_text("Mở File"), _normalize_text("Mo File")}
        )
        if should_attempt:
            so_den = _clean_cell_text(row_dict.get("Số đến", row_dict.get("so_den", "")))
            so_ky_hieu = _clean_cell_text(
                row_dict.get("ký hiệu", row_dict.get("so_ky_hieu_col", row_dict.get("Số ký hiệu", "")))
            )
            agency = _clean_cell_text(
                row_dict.get(
                    "cơ quan ban hành",
                    row_dict.get("don_vi_ban_hanh_col", row_dict.get("Cơ quan ban hành", "")),
                )
            )
            repaired_formula = ""
            for key in _row_key(row_dict, so_den, so_ky_hieu, agency):
                repaired_formula = manifest_index.get(key, "")
                if repaired_formula:
                    break
            if repaired_formula:
                row_dict["download_path"] = repaired_formula
                row_dict["file download"] = repaired_formula
            elif visible_label in {_normalize_text("Mở File"), _normalize_text("Mo File")}:
                row_dict["download_path"] = ""
                row_dict["file download"] = ""
        repaired_rows.append(row_dict)
    return pd.DataFrame(repaired_rows, columns=df.columns)


def _is_default_excel_fill(cell) -> bool:
    fill = cell.fill
    return (
        fill is None
        or fill.fill_type is None
        or str(fill.fgColor.rgb or "") in {"00000000", "00FFFFFF", ""}
    )


def _snapshot_user_excel_format(file_path: str, sheet_name: str) -> dict:
    if not os.path.exists(file_path):
        return {}
    try:
        wb = openpyxl.load_workbook(file_path)
        if sheet_name not in wb.sheetnames:
            wb.close()
            return {}
        ws = wb[sheet_name]
        header_row = _scan_excel_header_row(ws)
        headers = {
            col_idx: _clean_cell_text(ws.cell(header_row, col_idx).value)
            for col_idx in range(1, ws.max_column + 1)
        }
        header_to_col = {name: col_idx for col_idx, name in headers.items() if name}

        def row_key(row_idx: int) -> str:
            parts = []
            for col_name in (
                "Record ID",
                "S? ??n",
                "H?nh th?c",
                "k? hi?u",
                "tr?ch y?u",
                "c? quan ban h?nh",
            ):
                col_idx = header_to_col.get(col_name)
                if col_idx:
                    parts.append(_normalize_text(ws.cell(row_idx, col_idx).value))
            return "|".join(parts).strip("|")

        snapshot = {
            "column_widths": {},
            "row_heights": {},
            "cell_styles": {},
            "header_styles": {},
            "freeze_panes": ws.freeze_panes,
            "auto_filter_ref": getattr(ws.auto_filter, "ref", None),
            "data_validations": [],
            "conditional_formatting": {},
        }
        for col_idx, col_name in headers.items():
            if not col_name:
                continue
            letter = ws.cell(header_row, col_idx).column_letter
            width = ws.column_dimensions[letter].width
            if width:
                snapshot["column_widths"][col_name] = width
            snapshot["header_styles"][col_name] = _excel_style_snapshot(
                ws.cell(header_row, col_idx)
            )

        for row_idx in range(header_row + 1, ws.max_row + 1):
            key = row_key(row_idx)
            if not key:
                continue
            height = ws.row_dimensions[row_idx].height
            if height:
                snapshot["row_heights"][key] = height
            cell_styles = {}
            for col_idx, col_name in headers.items():
                if col_name:
                    cell_styles[col_name] = _excel_style_snapshot(ws.cell(row_idx, col_idx))
            snapshot["cell_styles"][key] = cell_styles
        try:
            for dv in getattr(getattr(ws, "data_validations", None), "dataValidation", []) or []:
                snapshot["data_validations"].append(deepcopy(dv))
        except Exception as exc:
            logger.debug("[ExcelFormat] Skip data validation snapshot: %s", exc)
        try:
            snapshot["conditional_formatting"] = deepcopy(
                getattr(ws.conditional_formatting, "_cf_rules", {}) or {}
            )
        except Exception as exc:
            logger.debug("[ExcelFormat] Skip conditional formatting snapshot: %s", exc)
        wb.close()
        return snapshot
    except Exception as exc:
        logger.debug("[ExcelFormat] Skip user format snapshot: %s", exc)
        return {}


def _restore_user_excel_format(
    ws, frame_df: pd.DataFrame, snapshot: dict, header_row: int
) -> None:
    if not snapshot:
        return
    frame_columns = list(frame_df.columns)
    header_to_col = {name: idx + 1 for idx, name in enumerate(frame_columns)}

    for col_name, width in snapshot.get("column_widths", {}).items():
        col_idx = header_to_col.get(col_name)
        if col_idx:
            ws.column_dimensions[get_column_letter(col_idx)].width = width

    for col_name, style in snapshot.get("header_styles", {}).items():
        col_idx = header_to_col.get(col_name)
        if col_idx:
            _apply_excel_style_snapshot(ws.cell(header_row, col_idx), style)

    def row_key(row_data: dict) -> str:
        parts = []
        for col_name in (
                "Record ID",
                "S? ??n",
                "H?nh th?c",
                "k? hi?u",
                "tr?ch y?u",
                "c? quan ban h?nh",
            ):
            if col_name in row_data:
                parts.append(_normalize_text(row_data.get(col_name, "")))
        return "|".join(parts).strip("|")

    for df_idx, row_data in enumerate(frame_df.to_dict(orient="records"), start=header_row + 1):
        key = row_key(row_data)
        if not key:
            continue
        height = snapshot.get("row_heights", {}).get(key)
        if height:
            ws.row_dimensions[df_idx].height = height
        cell_styles = snapshot.get("cell_styles", {}).get(key, {})
        for col_name, style in cell_styles.items():
            col_idx = header_to_col.get(col_name)
            if col_idx:
                _apply_excel_style_snapshot(ws.cell(df_idx, col_idx), style)
    freeze_panes = snapshot.get("freeze_panes")
    if freeze_panes:
        ws.freeze_panes = freeze_panes
    auto_filter_ref = snapshot.get("auto_filter_ref")
    if auto_filter_ref:
        ws.auto_filter.ref = auto_filter_ref
    try:
        for dv in snapshot.get("data_validations", []) or []:
            ws.add_data_validation(deepcopy(dv))
    except Exception as exc:
        logger.debug("[ExcelFormat] Skip data validation restore: %s", exc)
    try:
        cf_rules = snapshot.get("conditional_formatting", {}) or {}
        if cf_rules:
            ws.conditional_formatting._cf_rules = deepcopy(cf_rules)
    except Exception as exc:
        logger.debug("[ExcelFormat] Skip conditional formatting restore: %s", exc)


def _snapshot_sheet_coordinate_format(ws) -> dict:
    """Snapshot sheet formatting by cell coordinate for bot-managed sheets like Report task."""
    snapshot = {
        "column_widths": {},
        "row_heights": {},
        "cell_styles": {},
    }
    try:
        for col_idx in range(1, ws.max_column + 1):
            letter = get_column_letter(col_idx)
            width = ws.column_dimensions[letter].width
            if width:
                snapshot["column_widths"][letter] = width
        for row_idx in range(1, ws.max_row + 1):
            height = ws.row_dimensions[row_idx].height
            if height:
                snapshot["row_heights"][row_idx] = height
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None:
                    snapshot["cell_styles"][cell.coordinate] = _excel_style_snapshot(cell)
    except Exception as exc:
        logger.debug("[ExcelFormat] Skip coordinate snapshot: %s", exc)
    return snapshot


def _restore_sheet_coordinate_format(ws, snapshot: dict) -> None:
    if not snapshot:
        return
    try:
        for letter, width in snapshot.get("column_widths", {}).items():
            ws.column_dimensions[letter].width = width
        for row_idx, height in snapshot.get("row_heights", {}).items():
            ws.row_dimensions[int(row_idx)].height = height
        for coordinate, style in snapshot.get("cell_styles", {}).items():
            if ws[coordinate].value is not None:
                _apply_excel_style_snapshot(ws[coordinate], style)
    except Exception as exc:
        logger.debug("[ExcelFormat] Skip coordinate restore: %s", exc)


def _apply_legacy_excel_widths(
    ws,
    frame_columns: list[str],
    format_snapshot: dict | None = None,
) -> bool:
    width_map = _legacy_excel_width_map(ws.title)
    if not width_map:
        return False
    snapshot_widths = set((format_snapshot or {}).get("column_widths", {}).keys())
    changed = False
    for col_idx, col_name in enumerate(frame_columns, 1):
        if col_name in snapshot_widths:
            continue
        target_width = width_map.get(str(col_name))
        if target_width is None:
            continue
        letter = get_column_letter(col_idx)
        current_width = ws.column_dimensions[letter].width
        target_width = _safe_float(target_width, current_width or 0)
        if current_width is None or abs(float(current_width) - float(target_width)) > 0.01:
            ws.column_dimensions[letter].width = target_width
            changed = True
    return changed


def _apply_excel_readability_defaults(
    ws,
    *,
    header_rows: set[int] | None = None,
    max_width: int = 50,
    min_width: int = 8,
    format_rules: dict | None = None,
) -> None:
    """
    Apply bot defaults: wrap text, header 11 bold, data 10, and content-based column widths.

    Call this before restoring user snapshots so manual formatting wins.
    """
    header_rows = header_rows or {1}
    format_rules = format_rules or _excel_format_rules()
    header_font_size = _safe_float(format_rules.get("header_font_size"), 10)
    data_font_size = _safe_float(format_rules.get("data_font_size"), 9)
    tracelog_font_size = _safe_float(format_rules.get("tracelog_font_size"), data_font_size)
    van_ban_tra_loi_font_size = _safe_float(
        format_rules.get("van_ban_tra_loi_font_size"),
        max(7.0, data_font_size - 1.0),
    )
    main_header_row = min(header_rows) if header_rows else 1
    widths: dict[int, int] = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            is_header = cell.row in header_rows
            header_value = ws.cell(main_header_row, cell.column).value if header_rows else ""
            is_tracelog = "tracelog" in _normalized_header(header_value)
            is_van_ban_tra_loi = "van ban tra loi" in _normalized_header(header_value)
            try:
                font = copy(cell.font)
                if is_header:
                    font.sz = header_font_size
                elif is_tracelog:
                    font.sz = tracelog_font_size
                elif is_van_ban_tra_loi:
                    font.sz = van_ban_tra_loi_font_size
                else:
                    font.sz = data_font_size
                if is_header:
                    font.bold = True
                cell.font = font
            except Exception:
                pass
            try:
                alignment = copy(cell.alignment)
                alignment.wrap_text = True
                if not alignment.vertical:
                    alignment.vertical = "top"
                cell.alignment = alignment
            except Exception:
                pass
            for part in str(cell.value).splitlines() or [""]:
                widths[cell.column] = max(widths.get(cell.column, 0), len(part))

    for col_idx, width in widths.items():
        col_letter = get_column_letter(col_idx)
        current_width = ws.column_dimensions[col_letter].width or 0
        target_width = min(max(width + 2, min_width), max_width)
        preserve_user_widths = bool(format_rules.get("preserve_user_column_widths", True))
        if (not preserve_user_widths) or target_width > current_width or current_width <= 13:
            ws.column_dimensions[col_letter].width = target_width


def _estimate_wrapped_line_count(text: str, width: float, chars_per_width_unit: float) -> int:
    capacity = max(8, int(max(width, 8) * max(chars_per_width_unit, 0.5)))
    total = 0
    for raw_line in str(text or "").splitlines() or [""]:
        line = raw_line.strip()
        if not line:
            total += 1
            continue
        words = line.split()
        current = 0
        line_count = 1
        for word in words:
            word_len = len(word)
            if current and current + 1 + word_len > capacity:
                line_count += 1
                current = word_len
            else:
                current = word_len if not current else current + 1 + word_len
            if word_len > capacity:
                line_count += max(0, math.ceil(word_len / capacity) - 1)
                current = word_len % capacity
        total += line_count
    return max(1, total)


def _apply_excel_row_autofit(
    ws,
    *,
    header_row: int = 1,
    format_rules: dict | None = None,
) -> None:
    format_rules = format_rules or _excel_format_rules()
    if not format_rules.get("autofit_rows_after_user_format", True):
        return
    baseline_name = _normalized_header(format_rules.get("baseline_column", "trÃ­ch yáº¿u"))
    baseline_col = None
    for col_idx in range(1, ws.max_column + 1):
        header = _normalized_header(ws.cell(header_row, col_idx).value)
        if header == baseline_name or (baseline_name and baseline_name in header):
            baseline_col = col_idx
            break
    if baseline_col is None and ws.max_column >= 5:
        # Daily_Tasks keeps "trich yeu" as the mapping baseline at column E.
        baseline_col = 5
    extra_cols: list[int] = []
    raw_extra = format_rules.get("row_autofit_extra_columns", [])
    if isinstance(raw_extra, str):
        raw_extra = [raw_extra]
    if isinstance(raw_extra, (list, tuple, set)):
        wanted = {_normalized_header(name) for name in raw_extra if _normalized_header(name)}
        for col_idx in range(1, ws.max_column + 1):
            header = _normalized_header(ws.cell(header_row, col_idx).value)
            if header in wanted or any(name in header for name in wanted):
                if col_idx != baseline_col:
                    extra_cols.append(col_idx)
    if baseline_col is None and not extra_cols:
        return

    baseline_width = 50
    if baseline_col is not None:
        baseline_letter = get_column_letter(baseline_col)
        baseline_width = ws.column_dimensions[baseline_letter].width or 50
    chars_per_width = _safe_float(format_rules.get("baseline_chars_per_width_unit"), 1.12)
    min_height = _safe_float(format_rules.get("min_row_height"), 18)
    max_height = _safe_float(format_rules.get("max_row_height"), 120)
    per_line = _safe_float(format_rules.get("row_height_per_line"), 13.5)
    padding = _safe_float(format_rules.get("row_extra_padding"), 4)

    for row_idx in range(header_row, ws.max_row + 1):
        row_lines = 1
        baseline_text = str(ws.cell(row_idx, baseline_col).value or "") if baseline_col else ""
        if row_idx > header_row and baseline_col and baseline_text:
            row_lines = max(
                row_lines,
                _estimate_wrapped_line_count(baseline_text, baseline_width, chars_per_width),
            )
        if row_idx > header_row:
            for col_idx in extra_cols:
                extra_text = str(ws.cell(row_idx, col_idx).value or "")
                if not extra_text:
                    continue
                extra_width = (
                    ws.column_dimensions[get_column_letter(col_idx)].width or baseline_width
                )
                row_lines = max(
                    row_lines,
                    min(
                        _estimate_wrapped_line_count(extra_text, extra_width, chars_per_width),
                        8,
                    ),
                )
        for cell in ws[row_idx]:
            try:
                alignment = copy(cell.alignment)
                alignment.wrap_text = True
                if row_idx > header_row and not alignment.vertical:
                    alignment.vertical = "top"
                cell.alignment = alignment
            except Exception:
                pass
        target_height = min(max(row_lines * per_line + padding, min_height), max_height)
        if row_idx == header_row:
            target_height = max(min_height, min(target_height, 32))
        ws.row_dimensions[row_idx].height = target_height


def _duplicate_exact_key(row: dict) -> str:
    return "|".join(
        _normalize_text(row.get(field_name, "")) for field_name in _DUPLICATE_SOURCE_FIELDS
    )


def _duplicate_cluster_key(row: dict, dup_counts: dict) -> str:
    fields = [(field_name, row.get(field_name, "")) for field_name in _DUPLICATE_SOURCE_FIELDS]
    for field_name, field_value in fields:
        norm = _normalize_text(field_value)
        if norm and dup_counts.get(field_name, {}).get(norm, 0) > 1:
            return norm
    return ""


def log_performance(
    stc_work_dir: str,
    task_name: str,
    phase: str,
    start_time: float,
    end_time: float,
    item_count: int,
    notes: str = "",
):
    """
    Ghi nháº­n thá»i gian thá»±c thi (Performance Telemetry) Ä‘á»ƒ tÃ¬m ra khung giá» máº¡ng STC á»•n Ä‘á»‹nh nháº¥t.
    """
    import csv
    import os
    from datetime import datetime

    log_file = os.path.join(stc_work_dir, "performance_metrics.csv")
    file_exists = os.path.exists(log_file)

    duration = round(end_time - start_time, 2)
    avg_time = round(duration / item_count, 2) if item_count > 0 else 0

    try:
        with open(log_file, mode="a", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            if not file_exists:
                writer.writerow(
                    [
                        "Timestamp",
                        "Khung_Giá»",
                        "Task",
                        "Giai_Äoáº¡n",
                        "Tá»•ng_Thá»i_Gian(s)",
                        "Sá»‘_LÆ°á»£ng",
                        "Trung_BÃ¬nh(s/item)",
                        "Ghi_ChÃº",
                    ]
                )

            now = datetime.now()
            writer.writerow(
                [
                    now.strftime("%Y-%m-%d %H:%M:%S"),
                    now.strftime("%H"),
                    task_name,
                    phase,
                    duration,
                    item_count,
                    avg_time,
                    notes,
                ]
            )
    except Exception as e:
        logger.warning(f"KhÃ´ng thá»ƒ ghi log hiá»‡u suáº¥t: {e}")


def load_checkpoint(checkpoint_file: str) -> dict:
    default_state = {"processed_ids": [], "last_stage": "Init", "total_tasks": 0}
    backup_file = f"{checkpoint_file}.bak"
    shadow_file = _checkpoint_shadow_file(checkpoint_file)
    candidates = []
    for candidate in (checkpoint_file, backup_file, shadow_file):
        if os.path.exists(candidate):
            candidates.append(candidate)
    candidates.sort(key=lambda item: os.path.getmtime(item), reverse=True)
    for candidate in candidates:
        if not os.path.exists(candidate):
            continue
        try:
            with open(candidate, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                return data
        except Exception as e:
            notify_user(
                f"Failed to read checkpoint source {os.path.basename(candidate)}, trying fallback. Error: {e}",
                "WARNING",
            )
    return default_state


def _retryable_checkpoint_write_error(exc: Exception) -> bool:
    if isinstance(exc, PermissionError):
        return True
    if not isinstance(exc, OSError):
        return False
    return getattr(exc, "winerror", None) in {5, 32, 33}


def _checkpoint_shadow_file(checkpoint_file: str) -> str:
    base = Path(checkpoint_file)
    shadow_dir = base.parent / ".checkpoint_shadow"
    return str(shadow_dir / f"{base.name}.shadow.json")


def _write_text_atomic_retry(path: str, payload: str, *, attempts: int = 6) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    last_exc: Exception | None = None
    for attempt in range(1, attempts + 1):
        tmp_file = f"{path}.{os.getpid()}.{int(time.time() * 1000)}.{attempt}.tmp"
        try:
            with open(tmp_file, "w", encoding="utf-8") as f:
                f.write(payload)
                f.flush()
                try:
                    os.fsync(f.fileno())
                except Exception:
                    pass
            os.replace(tmp_file, path)
            return
        except Exception as exc:
            last_exc = exc
            try:
                if os.path.exists(tmp_file):
                    os.remove(tmp_file)
            except Exception:
                pass
            if not _retryable_checkpoint_write_error(exc) or attempt >= attempts:
                raise
            time.sleep(min(1.2, 0.15 * attempt))
    if last_exc is not None:
        raise last_exc


def save_checkpoint(checkpoint_file: str, state: dict):
    try:
        os.makedirs(os.path.dirname(checkpoint_file), exist_ok=True)
        state["last_updated"] = datetime.now().isoformat()
        backup_file = f"{checkpoint_file}.bak"
        shadow_file = _checkpoint_shadow_file(checkpoint_file)
        payload = json.dumps(state, ensure_ascii=False, indent=4)
        errors: list[str] = []
        saved_targets: list[str] = []
        for label, path in (
            ("primary", checkpoint_file),
            ("backup", backup_file),
            ("shadow", shadow_file),
        ):
            try:
                _write_text_atomic_retry(path, payload)
                saved_targets.append(label)
            except Exception as exc:
                errors.append(f"{label}: {exc}")
        if not saved_targets:
            raise OSError("; ".join(errors) or "checkpoint save failed")
        if "primary" not in saved_targets:
            logger.warning(
                "[L] Primary checkpoint locked; saved fallback checkpoint via %s. Errors: %s",
                ", ".join(saved_targets),
                " | ".join(errors) if errors else "n/a",
            )
        elif errors:
            logger.warning("[L] Partial checkpoint save: %s", " | ".join(errors))
    except Exception as e:
        logger.error(f"[L] Failed to save checkpoint: {e}")


def abbreviate_agency_name(name: str) -> str:
    if not name:
        return "UNKNOWN"
    words = name.upper().split()
    return "".join([w[0] for w in words if w])


def format_filename(row_data: dict) -> str:
    return f"{build_download_stem(row_data)}.pdf"


async def continuous_file_monitor(download_dir: str, timeout_sec: int = 60) -> str:
    logger.info(f"[B] Starting ContinuousFileMonitor in: {download_dir}")
    start_time = datetime.now()

    while (datetime.now() - start_time).total_seconds() < timeout_sec:
        await asyncio.sleep(1)
        crdownloads = glob.glob(os.path.join(download_dir, "*.crdownload"))
        tmp_files = glob.glob(os.path.join(download_dir, "*.tmp"))

        if crdownloads or tmp_files:
            continue

        all_files = [f for f in glob.glob(os.path.join(download_dir, "*")) if os.path.isfile(f)]
        if not all_files:
            continue

        latest_file = max(all_files, key=os.path.getctime)
        size1 = os.path.getsize(latest_file)
        await asyncio.sleep(0.5)
        size2 = os.path.getsize(latest_file)

        if size1 == size2 and size1 > 0:
            return latest_file

    raise TimeoutError("[ERROR] File download timed out or did not stabilize.")


async def force_click_4_layer(
    page: Page,
    locator: Locator,
    selector_text: str = None,
    fallback_coords: tuple = None,
) -> bool:
    try:
        # Increase timeout and add wait_for to ensure element is attached
        await locator.wait_for(state="attached", timeout=5000)
        await locator.click(force=True, timeout=5000)
        return True
    except Exception:
        try:
            await locator.evaluate(
                "node => node.dispatchEvent(new Event('click', { bubbles: true }))"
            )
            return True
        except Exception:
            if selector_text:
                try:
                    fallback_locator = page.locator(f"text='{selector_text}'").first
                    await fallback_locator.wait_for(state="attached", timeout=5000)
                    await fallback_locator.click(force=True, timeout=5000)
                    return True
                except Exception:
                    pass
            if fallback_coords:
                try:
                    x, y = fallback_coords
                    await page.mouse.click(x, y)
                    return True
                except Exception:
                    return False
            return False


async def search_secret(
    page: Page,
    input_locator: Locator,
    search_value: str,
    submit_button_locator: Locator,
):
    await input_locator.fill(search_value)
    await asyncio.sleep(0.5)
    await page.keyboard.press("Enter")
    await force_click_4_layer(page, submit_button_locator, selector_text="TÃ¬m kiáº¿m")


async def extract_data_from_table(
    page: Page,
    table_selector: str = "#dt_basic",
    collector=None,
    page_number: int | None = None,
    total_pages: int | None = None,
) -> list:
    notify_user("Äang quÃ©t danh sÃ¡ch tÃ i liá»‡u tá»« báº£ng dá»¯ liá»‡u...", "INFO")

    possible_selectors = [
        "#dt_basic",
        table_selector,
        "table.dataTable",
        "table.table-striped",
    ]

    found_selector = None
    structure_strategy = "unknown"

    # HÃ m há»— trá»£ tÃ¬m selector trÃªn má»™t page/frame cá»¥ thá»ƒ
    async def find_in_context(ctx):
        for selector in possible_selectors:
            try:
                if await ctx.locator(selector).count() > 0:
                    return selector
            except Exception:
                pass
        return None

    # TÃ¬m trÃªn context hiá»‡n táº¡i trÆ°á»›c
    found_selector = await find_in_context(page)
    target_context = page

    # Náº¿u khÃ´ng tÃ¬m tháº¥y vÃ  page lÃ  má»™t Page (chá»© khÃ´ng pháº£i Frame), thá»­ duyá»‡t qua cÃ¡c frames
    if not found_selector and hasattr(page, "frames"):
        for f in page.frames:
            found = await find_in_context(f)
            if found:
                found_selector = found
                target_context = f
                break

    if not found_selector:
        logger.warning("KhÃ´ng tÃ¬m tháº¥y báº£ng dá»¯ liá»‡u. CÃ³ thá»ƒ báº£ng trá»‘ng hoáº·c giao diá»‡n Ä‘á»•i.")
        if collector is not None and hasattr(collector, "record_stage"):
            try:
                collector.record_stage(
                    "table_structure",
                    outcome="failure",
                    detail="table selector not found",
                    selector=table_selector,
                    page=page_number,
                    total=total_pages,
                )
            except Exception:
                pass
        return []

    # Chá» cho dá»¯ liá»‡u (AJAX) táº£i vÃ o báº£ng. Chá» Ã­t nháº¥t 1 dÃ²ng xuáº¥t hiá»‡n hoáº·c timeout 15s.
    notify_user("Äang chá» dá»¯ liá»‡u táº£i vÃ o báº£ng (Ä‘á»£i tá»‘i Ä‘a 15s)...", "INFO")
    try:
        await target_context.wait_for_selector(
            f"{found_selector} > tbody > tr", state="attached", timeout=15000
        )
        await asyncio.sleep(2)
    except Exception:
        notify_user("QuÃ¡ thá»i gian chá» táº£i dá»¯ liá»‡u (cÃ³ thá»ƒ danh sÃ¡ch Ä‘ang rá»—ng).", "WARNING")

    header_texts = []
    try:
        header_texts = await target_context.locator(f"{found_selector} thead th").all_inner_texts()
    except Exception:
        try:
            header_texts = await target_context.locator(
                f"{found_selector} thead tr th"
            ).all_inner_texts()
        except Exception:
            header_texts = []

    header_aliases = {
        "stt": {"stt", "sothutu", "so_thu_tu", "rownumber"},
        "so_den": {
            "soden",
            "sodenvanban",
            "sodenvb",
            "sodenvanbanso",
            "sodenvb",
            "sodenvanban",
        },
        "hinh_thuc_col": {"hinhthuc", "hinhthucvb", "loaivanban", "loaivb"},
        "so_ky_hieu_col": {"sokyhieu", "sokyhieuvanban", "sokyhieuvb"},
        "ngay_van_ban_col": {"ngaybanhanh", "ngayvanban", "ngayky", "ngaybanhanhvb"},
        "ngay_den_col": {"ngayden", "ngaynhan", "ngayvanden"},
        "don_vi_ban_hanh_col": {"coquanbanhanh", "donvibanhanh", "coquan", "donvi"},
        "trich_yeu_col": {"trichyeu", "tomtat", "noidung", "trichyeuvanban"},
        "han_xu_ly_col": {"hanxuly", "hantiepxu", "hanguiai", "hanxulyvb"},
        "linh_vuc_col": {"linhvuc", "nganh", "chuyennganh"},
        "tra_lai_vb_col": {"tralaivb", "tralai", "tralai_vb"},
        "chuyen_xu_ly_col": {"chuyenxuly", "chuyenvanban", "chuyenvanbanxuly"},
        "van_ban_tra_loi_col": {"vanbantraloi", "vbtraloi", "traloi_vanban"},
    }
    header_to_field = {}
    for idx, header in enumerate(header_texts):
        norm_header = _normalize_text(header)
        for field_name, aliases in header_aliases.items():
            if norm_header in aliases:
                header_to_field[idx] = field_name
                break

    data = []

    # [PHÆ¯Æ NG ÃN 1] CÃ o thÃ´ng qua JS Evaluate (SiÃªu nhanh, nhÆ°ng cÃ³ thá»ƒ rá»›t náº¿u DOM áº£o cá»§a ASP.X Ä‘Ã¨)
    try:
        js_data = await target_context.evaluate(f"""() => {{
            let results = [];
            const rows = document.querySelectorAll('{found_selector} > tbody > tr');
            for(let i=0; i<rows.length; i++) {{
                let node = rows[i];
                let item = {{}};
                const attrs = node.attributes;
                for(let j=0; j<attrs.length; j++) {{
                    item[attrs[j].name] = attrs[j].value;
                }}
                const tds = node.querySelectorAll('td');
                for(let j=0; j<tds.length; j++) {{
                    const cellStyle = window.getComputedStyle(tds[j]);
                    const innerText = (tds[j].innerText || '').trim().replace(/\\n/g, ' ');
                    const textContent = (tds[j].textContent || '').trim().replace(/\\n/g, ' ');
                    const rect = tds[j].getBoundingClientRect();
                    item['col_' + j] = innerText || textContent;
                    item['col_' + j + '_inner_text'] = innerText;
                    item['col_' + j + '_text_content'] = textContent;
                    item['col_' + j + '_visible'] = (
                        cellStyle.display !== 'none'
                        && cellStyle.visibility !== 'hidden'
                        && rect.width > 0
                        && rect.height > 0
                    ) ? '1' : '0';
                    item['col_' + j + '_color'] = cellStyle.color || '';
                    item['col_' + j + '_background_color'] = cellStyle.backgroundColor || '';
                    item['col_' + j + '_class'] = tds[j].className || '';
                    item['col_' + j + '_style'] = tds[j].getAttribute('style') || '';
                }}
                item['status'] = 'Pending';
                const rowStyle = window.getComputedStyle(node);
                const firstCell = node.querySelector('td');
                const firstCellStyle = firstCell ? window.getComputedStyle(firstCell) : null;
                item['portal_row_color'] = rowStyle.color || '';
                item['portal_row_background_color'] = rowStyle.backgroundColor || '';
                item['portal_row_class'] = node.className || '';
                item['portal_row_style'] = node.getAttribute('style') || '';
                item['portal_cell_color'] = firstCellStyle ? (firstCellStyle.color || '') : '';
                item['portal_cell_background_color'] = firstCellStyle ? (firstCellStyle.backgroundColor || '') : '';
                item['portal_color_raw'] = item['portal_cell_color'] || item['portal_row_color'] || '';
                
                if (!item['tridrecord'] && item['flyid']) item['tridrecord'] = item['flyid'];
                if (!item['flyid'] && item['tridrecord']) item['flyid'] = item['tridrecord'];
                results.push(item);
            }}
            return results;
        }}""")
        if js_data and len(js_data) > 0 and len(js_data[0].keys()) > 5:
            data = js_data
            structure_strategy = "js_evaluate"
            logger.info("[Extract] Láº¥y data thÃ nh cÃ´ng báº±ng JS Evaluate (PhÆ°Æ¡ng Ã¡n 1).")
    except Exception as e:
        logger.warning(f"[Extract] PhÆ°Æ¡ng Ã¡n 1 (JS) tháº¥t báº¡i: {e}")

    # [PHÆ¯Æ NG ÃN 2] CÃ o trá»±c tiáº¿p qua Playwright Locators náº¿u JS Evaluate tháº¥t báº¡i hoáº·c tráº£ data rá»—ng
    if not data:
        logger.info("[Extract] Báº­t PhÆ°Æ¡ng Ã¡n 2: DÃ¹ng Playwright Locators thuáº§n.")
        rows = await target_context.locator(f"{found_selector} > tbody > tr").all()
        for row in rows:
            try:
                row_data = await row.evaluate("""node => {
                    let data = {};
                    
                    // Get row attributes
                    const attrs = node.attributes;
                    for(let i = 0; i < attrs.length; i++) {
                        data[attrs[i].name] = attrs[i].value;
                    }
                    
                    // Also get all td texts into an array
                    const tds = node.querySelectorAll('td');
                    for(let i = 0; i < tds.length; i++) {
                        const cellStyle = window.getComputedStyle(tds[i]);
                        const innerText = (tds[i].innerText || '').trim().replace(/\\n/g, ' ');
                        const textContent = (tds[i].textContent || '').trim().replace(/\\n/g, ' ');
                        const rect = tds[i].getBoundingClientRect();
                        data[`col_${i}`] = innerText || textContent;
                        data[`col_${i}_inner_text`] = innerText;
                        data[`col_${i}_text_content`] = textContent;
                        data[`col_${i}_visible`] = (
                            cellStyle.display !== 'none'
                            && cellStyle.visibility !== 'hidden'
                            && rect.width > 0
                            && rect.height > 0
                        ) ? '1' : '0';
                        data[`col_${i}_color`] = cellStyle.color || '';
                        data[`col_${i}_background_color`] = cellStyle.backgroundColor || '';
                        data[`col_${i}_class`] = tds[i].className || '';
                        data[`col_${i}_style`] = tds[i].getAttribute('style') || '';
                    }
                    
                    data['status'] = 'Pending';
                    const rowStyle = window.getComputedStyle(node);
                    const firstCell = node.querySelector('td');
                    const firstCellStyle = firstCell ? window.getComputedStyle(firstCell) : null;
                    data['portal_row_color'] = rowStyle.color || '';
                    data['portal_row_background_color'] = rowStyle.backgroundColor || '';
                    data['portal_row_class'] = node.className || '';
                    data['portal_row_style'] = node.getAttribute('style') || '';
                    data['portal_cell_color'] = firstCellStyle ? (firstCellStyle.color || '') : '';
                    data['portal_cell_background_color'] = firstCellStyle ? (firstCellStyle.backgroundColor || '') : '';
                    data['portal_color_raw'] = data['portal_cell_color'] || data['portal_row_color'] || '';
                    
                    // Ensure critical keys exist by mapping from alternatives if missing
                    if (!data['tridrecord'] && data['flyid']) {
                        data['tridrecord'] = data['flyid'];
                    }
                    if (!data['flyid'] && data['tridrecord']) {
                        data['flyid'] = data['tridrecord'];
                    }
                    
                    return data;
                }""")
                data.append(row_data)
                structure_strategy = "playwright_locators"
            except Exception:
                pass

    # [PHÆ¯Æ NG ÃN 3] DÃ nh riÃªng cho báº£ng trá»‘ng do jQuery Render cá»§a há»‡ thá»‘ng cÅ©
    if not data:
        logger.info("[Extract] Báº­t PhÆ°Æ¡ng Ã¡n 3: Kiá»ƒm tra HTML thuáº§n Ä‘á»ƒ báº¯t nhá»¯ng dÃ²ng áº©n.")
        try:
            html = await target_context.locator(f"{found_selector} > tbody").inner_html()
            if "tridrecord" in html or "flyid" in html:
                notify_user(
                    "Dá»¯ liá»‡u cÃ³ tá»“n táº¡i trong HTML nhÆ°ng DOM bÃ¡o trá»‘ng. CÃ³ thá»ƒ do lá»—i Table Filter cá»§a ASP.X.",
                    "WARNING",
                )
                structure_strategy = "html_fallback"
                # Reload láº¡i trang hoáº·c refresh filter á»Ÿ Ä‘Ã¢y náº¿u cáº§n thiáº¿t á»Ÿ ngoÃ i logic vÃ²ng láº·p
        except Exception:
            pass

    final_data = []
    for row_data in data:
        try:
            # Lean raw ingress data once: keep business text, remove transport noise.
            row_data = {
                _clean_cell_text(raw_key): lean_raw_value(raw_value)
                for raw_key, raw_value in row_data.items()
                if _clean_cell_text(raw_key)
            }

            # Æ¯u tiÃªn giÃ¡ trá»‹ Ä‘Ã£ náº±m trong attribute cá»§a row náº¿u cÃ³.
            # Legacy ASP.X Ä‘Ã´i khi render lá»‡ch header/column, nÃªn khÃ´ng Ä‘Æ°á»£c
            # dÃ¹ng fallback vá»‹ trÃ­ chá»“ng láº¥n kiá»ƒu [0,1], [1,2] vÃ¬ sáº½ lÃ m lá»‡ch cá»™t.
            attr_aliases = {
                "stt": {"stt", "sothutu", "so_thu_tu", "rownumber"},
                "so_den": {"soden", "sodenvanban", "sodenvb", "sodenvanbanso"},
                "hinh_thuc_col": {"hinhthuc", "hinhthucvb", "loaivanban", "loaivb"},
                "so_ky_hieu_col": {"sokyhieu", "sokyhieuvanban", "sokyhieuvb"},
                "ngay_van_ban_col": {"ngaybanhanh", "ngayvanban", "ngayky", "ngaybanhanhvb"},
                "ngay_den_col": {"ngayden", "ngaynhan", "ngayvanden"},
                "don_vi_ban_hanh_col": {"coquanbanhanh", "donvibanhanh", "coquan", "donvi"},
                "trich_yeu_col": {"trichyeu", "tomtat", "noidung", "trichyeuvanban"},
                "han_xu_ly_col": {"hanxuly", "hantiepxu", "hanguiai", "hanxulyvb"},
                "linh_vuc_col": {"linhvuc", "nganh", "chuyennganh"},
                "tra_lai_vb_col": {"tralaivb", "tralai", "tralai_vb"},
                "chuyen_xu_ly_col": {"chuyenxuly", "chuyenvanban", "chuyenvanbanxuly"},
                "van_ban_tra_loi_col": {"vanbantraloi", "vbtraloi", "traloi_vanban"},
            }

            for raw_key, raw_value in list(row_data.items()):
                norm_key = _normalize_text(raw_key)
                for field_name, aliases in attr_aliases.items():
                    if norm_key in aliases:
                        _assign_if_empty(row_data, field_name, raw_value)

            for idx, field_name in header_to_field.items():
                _assign_if_empty(row_data, field_name, row_data.get(f"col_{idx}", ""))

            document_form = infer_document_form_from_record(row_data)
            if not document_form:
                document_form = _extract_document_form_from_raw_cells(row_data)
            if document_form and (
                not _clean_cell_text(row_data.get("hinh_thuc_col", ""))
                or _looks_like_role_code(row_data.get("hinh_thuc_col", ""))
            ):
                row_data["hinh_thuc_col"] = document_form

            positional_offset = 0
            if header_texts:
                first_header = _normalize_text(header_texts[0])
                if not first_header or first_header in {"chon", "select", "checkbox"}:
                    positional_offset = 1
                    logger.info(
                        "[Extract] Detected leading utility column; shifting positional fallback by 1."
                    )

            positional_fields = [
                # Keep the newer header-aware mapping first, then fall back to
                # the legacy ASPX portal positions that have proven stable.
                ("stt", [0 + positional_offset, 2]),
                ("so_den", [1 + positional_offset, 3, 2 + positional_offset]),
                ("hinh_thuc_col", [1 + positional_offset, 10, 11]),
                ("so_ky_hieu_col", [2 + positional_offset, 4, 6, 3 + positional_offset]),
                ("ngay_van_ban_col", [3 + positional_offset, 12, 11]),
                ("ngay_den_col", [4 + positional_offset, 13, 12]),
                ("don_vi_ban_hanh_col", [5 + positional_offset, 6, 16, 15]),
                ("trich_yeu_col", [6 + positional_offset, 5, 7, 4 + positional_offset]),
                ("han_xu_ly_col", [7 + positional_offset, 14, 13]),
                ("linh_vuc_col", [8 + positional_offset, 9, 10]),
                ("phong_xu_ly_col", [15]),
            ]
            for field_name, indexes in positional_fields:
                if _clean_cell_text(row_data.get(field_name, "")):
                    continue
                seen_indexes = set()
                for idx in indexes:
                    if idx in seen_indexes or idx is None or idx < 0:
                        continue
                    seen_indexes.add(idx)
                    if _assign_if_empty(row_data, field_name, row_data.get(f"col_{idx}", "")):
                        break

            deadline_indexes = [
                idx for idx, field_name in header_to_field.items() if field_name == "han_xu_ly_col"
            ] or [7 + positional_offset]
            for idx in deadline_indexes:
                deadline_color_hint = " ".join(
                    _clean_cell_text(row_data.get(key, ""))
                    for key in (
                        f"col_{idx}_color",
                        f"col_{idx}_background_color",
                        f"col_{idx}_class",
                        f"col_{idx}_style",
                    )
                    if _clean_cell_text(row_data.get(key, ""))
                )
                if deadline_color_hint:
                    row_data["han_xu_ly_color_raw"] = deadline_color_hint
                    row_data["portal_deadline_color_raw"] = deadline_color_hint
                    row_data["portal_color_label"] = _classify_portal_color(deadline_color_hint)
                    break

            # Cleanup spacing
            for key in [
                "so_ky_hieu_col",
                "hinh_thuc_col",
                "trich_yeu_col",
                "don_vi_ban_hanh_col",
                "ngay_van_ban_col",
                "ngay_den_col",
                "han_xu_ly_col",
                "tra_lai_vb_col",
                "chuyen_xu_ly_col",
                "van_ban_tra_loi_col",
            ]:
                if key in row_data and isinstance(row_data[key], str):
                    row_data[key] = _clean_cell_text(row_data[key])
            if _looks_like_role_code(row_data.get("hinh_thuc_col", "")):
                row_data["hinh_thuc_col"] = document_form or ""

            row_data["stt"] = _clean_cell_text(row_data.get("stt", ""))
            row_data["so_den"] = _clean_cell_text(
                _pick_first(
                    row_data,
                    "so_den",
                    "so_den_col",
                    "soden",
                    "sodenvanban",
                    "sodenvb",
                    "Sá»‘ Ä‘áº¿n",
                    default="",
                )
            )

            if (
                row_data.get("tridrecord")
                or row_data.get("flyid")
                or row_data.get("so_ky_hieu_col")
            ):
                final_data.append(row_data)
        except Exception as e:
            logger.warning(f"[L] Failed to extract row: {e}")

    if collector is not None and hasattr(collector, "record_structure"):
        try:
            collector.record_structure(
                selector=found_selector or table_selector,
                headers=header_texts,
                row_count=len(final_data),
                frame_url=getattr(target_context, "url", "") or "",
                strategy=structure_strategy,
                search_box_path="",
                page=page_number,
                total=total_pages,
                notes="extract_data_from_table",
            )
        except Exception:
            pass

    notify_user(f"ÄÃ£ tÃ¬m tháº¥y {len(final_data)} tÃ¡c vá»¥/tÃ i liá»‡u.", "SUCCESS")
    return final_data


async def export_to_excel_with_filters(
    data: list,
    output_dir: str,
    filename: str,
    core_visible_cols: list = None,
    append_existing: bool = False,
    preserve_missing_active_rows: bool = True,
):
    if core_visible_cols is None:
        core_visible_cols = list(_EXCEL_VISIBLE_CANONICAL_COLUMNS)
    if not data:
        notify_user("KhÃƒÂ´ng cÃƒÂ³ dÃ¡Â»Â¯ liÃ¡Â»â€¡u Ã„â€˜Ã¡Â»Æ’ xuÃ¡ÂºÂ¥t Excel.", "WARNING")
        return

    os.makedirs(output_dir, exist_ok=True)
    file_path = os.path.join(output_dir, filename)

    try:
        _check_soft_stop_requested_from_env(
            phase="Excel export start",
            detail=f"{os.path.basename(file_path)} | incoming_rows={len(data)}",
            current=0,
            total=max(len(data), 1),
        )
        logger.info(
            "[ExcelExport] entry path=%s rows=%s append_existing=%s requested_visible_cols=%s",
            file_path,
            len(data),
            append_existing,
            len(core_visible_cols or []),
        )
        snapshot_env = os.getenv("STC_ENABLE_EXCEL_FORMAT_SNAPSHOT", "").strip().lower()
        enable_format_snapshot = snapshot_env not in {"0", "false", "no", "off"}

        def _sanitize_excel_cell_value(value):
            if value is None:
                return ""
            try:
                if pd.isna(value):
                    return ""
            except Exception:
                pass
            if isinstance(value, (dict, list, tuple, set)):
                try:
                    value = json.dumps(value, ensure_ascii=False)
                except Exception:
                    value = str(value)
            if isinstance(value, str):
                text = ILLEGAL_CHARACTERS_RE.sub("", value)
                if len(text) > 32767:
                    text = text[:32767]
                return text
            if isinstance(value, (int, float, bool, datetime, date)):
                return value
            try:
                return ILLEGAL_CHARACTERS_RE.sub("", str(value))[:32767]
            except Exception:
                return ""

        def _sanitize_excel_frame(frame: pd.DataFrame) -> pd.DataFrame:
            sanitized = frame.copy()
            for col_name in sanitized.columns:
                sanitized[col_name] = sanitized[col_name].map(_sanitize_excel_cell_value)
            return sanitized

        def _safe_snapshot_user_excel_format(sheet_name: str) -> dict:
            if not file_exists:
                logger.info(
                    "[ExcelExport] snapshot skipped path=%s sheet=%s reason=file_missing",
                    file_path,
                    sheet_name,
                )
                return {}
            if not enable_format_snapshot:
                logger.info(
                    "[ExcelExport] snapshot skipped path=%s sheet=%s reason=disabled_for_stability",
                    file_path,
                    sheet_name,
                )
                return {}
            try:
                logger.info("[ExcelExport] snapshot start path=%s sheet=%s", file_path, sheet_name)
                snapshot = _snapshot_user_excel_format(file_path, sheet_name) or {}
                logger.info(
                    "[ExcelExport] snapshot done path=%s sheet=%s width=%s rows=%s cells=%s",
                    file_path,
                    sheet_name,
                    len(snapshot.get("column_widths", {})),
                    len(snapshot.get("row_heights", {})),
                    len(snapshot.get("cell_styles", {})),
                )
                return snapshot
            except Exception:
                logger.exception(
                    "[ExcelExport] snapshot failed path=%s sheet=%s",
                    file_path,
                    sheet_name,
                )
                return {}

        visible_columns = []
        for col in core_visible_cols:
            canonical = _canonical_excel_column_name(col) or _clean_cell_text(col)
            if canonical and canonical not in visible_columns:
                visible_columns.append(canonical)
        if "Record ID" not in visible_columns:
            visible_columns.append("Record ID")

        visible_source_keys = {
            "STT": ("stt", "STT"),
            "Số đến": ("so_den", "so_den_col", "Số đến", "Sá»‘ Ä‘áº¿n"),
            "Hình thức": (
                "hinh_thuc_col",
                "hinh_thuc",
                "loai_van_ban",
                "loaivanban",
                "Hình thức",
                "HÃ¬nh thá»©c",
            ),
            "ký hiệu": (
                "so_ky_hieu_col",
                "so_ky_hieu",
                "Số ký hiệu",
                "Sá»‘ kÃ½ hiá»‡u",
                "ký hiệu",
                "kÃ½ hiá»‡u",
            ),
            "trích yếu": (
                "trich_yeu_col",
                "trich_yeu",
                "Trích yếu",
                "TrÃ­ch yáº¿u",
                "trích yếu",
                "trÃ­ch yáº¿u",
            ),
            "cơ quan ban hành": (
                "don_vi_ban_hanh_col",
                "don_vi_ban_hanh",
                "Cơ quan ban hành",
                "cơ quan ban hành",
                "CÆ¡ quan ban hÃ nh",
                "cÆ¡ quan ban hÃ nh",
            ),
            "ngày đến": (
                "ngay_den_col",
                "ngay_den",
                "Ngày đến",
                "ngày đến",
                "NgÃ y Ä‘áº¿n",
                "ngÃ y Ä‘áº¿n",
            ),
            "hạn xử lý": (
                "han_xu_ly_col",
                "han_xu_ly",
                "Hạn xử lý",
                "hạn xử lý",
                "Háº¡n xá»­ lÃ½",
                "háº¡n xá»­ lÃ½",
            ),
            "Số ngày xử lý": (
                "deadline_days_display",
                "Số ngày xử lý",
                "Sá»‘ ngÃ y xá»­ lÃ½",
            ),
            "tracelog": ("tracelog", "Tracelog"),
            "file download": (
                "download_path",
                "file download",
                "Đường dẫn file lưu",
                "Ã„ÂÃ†Â°Ã¡Â»Âng dÃ¡ÂºÂ«n file lÃ†Â°u",
                "Ãƒâ€žÃ‚ÂÃƒâ€ Ã‚Â°ÃƒÂ¡Ã‚Â»Ã‚Âng dÃƒÂ¡Ã‚ÂºÃ‚Â«n file lÃƒâ€ Ã‚Â°u",
            ),
            "lý do kết thúc văn bản": (
                "ly_do_ket_thuc_vb_col",
                "ly_do_ket_thuc",
                "Lý do kết thúc văn bản",
                "Lí do kết thúc văn bản",
                "LÃ½ do káº¿t thÃºc vÄƒn báº£n",
                "lÃ­ do káº¿t thÃºc vÄƒn báº£n",
                "lÃ½ do káº¿t thÃºc vÄƒn báº£n",
            ),
            "Trả lại VB": ("tra_lai_vb_col", "Trả lại VB", "Tra lai VB", "Tráº£ láº¡i VB"),
            "Chuyển xử lý": (
                "chuyen_xu_ly_col",
                "chuyen_van_ban_col",
                "Chuyển xử lý",
                "Chuyển văn bản",
                "Chuyá»ƒn xá»­ lÃ½",
                "Chuyá»ƒn vÄƒn báº£n",
                "Chuyen xu ly",
            ),
            "Văn bản trả lời": (
                "van_ban_tra_loi_col",
                "Văn bản trả lời",
                "VÄƒn báº£n tráº£ lá»i",
                "Van ban tra loi",
            ),
            "Xoá dữ liệu": (
                "delete_data",
                "xoa_du_lieu",
                "Xoá dữ liệu",
                "Xóa dữ liệu",
                "XoÃ¡ dá»¯ liá»‡u",
                "XÃ³a dá»¯ liá»‡u",
            ),
            "Record ID": ("Record_ID", "record_id", "Record ID"),
        }

        portal_mapped_set = {
            "Số đến",
            "Hình thức",
            "ký hiệu",
            "trích yếu",
            "cơ quan ban hành",
            "ngày đến",
            "hạn xử lý",
            "Trả lại VB",
            "Chuyển xử lý",
            "Văn bản trả lời",
        }
        tool_generated_visible_set = {
            "STT",
            "tracelog",
            "file download",
            "lý do kết thúc văn bản",
            "Xoá dữ liệu",
            "Record ID",
        }
        compact_display_shadows = {
            "tracelog": "__full_internal_tracelog",
            "lý do kết thúc văn bản": "__full_internal_ly_do_ket_thuc_van_ban",
            "Record ID": "__full_internal_record_id",
            "Trả lại VB": "__full_internal_tra_lai_vb",
            "Chuyển xử lý": "__full_internal_chuyen_xu_ly",
            "Văn bản trả lời": "__full_internal_van_ban_tra_loi",
        }
        compact_width_overrides = {
            "tracelog": 18,
            "file download": 26,
            "lý do kết thúc văn bản": 18,
            "Văn bản trả lời": _safe_float(
                _excel_format_rules().get("van_ban_tra_loi_column_width"),
                20,
            ),
            "Xoá dữ liệu": 12,
            "Record ID": 16,
        }
        compact_preview_limits = {
            "tracelog": 80,
            "file download": 24,
            "lý do kết thúc văn bản": 24,
            "Văn bản trả lời": int(
                round(
                    _safe_float(
                        _excel_format_rules().get("van_ban_tra_loi_preview_limit"),
                        16,
                    )
                )
            ),
            "Xoá dữ liệu": 12,
            "Record ID": 18,
        }

        def _should_compact_display_value(value, *, min_length: int = 28) -> bool:
            text = _clean_cell_text(value)
            if not text:
                return False
            raw_text = "" if value is None else str(value)
            return len(text) > min_length or "\n" in raw_text or "\r" in raw_text

        def _build_compact_display_value(value, *, limit: int = 24) -> str:
            text = _clean_cell_text(value)
            if not text:
                return ""
            if len(text) <= limit:
                return text
            return text[: max(limit - 3, 1)].rstrip() + "..."

        for display_col, shadow_col in compact_display_shadows.items():
            existing_sources = tuple(visible_source_keys.get(display_col, ()))
            visible_source_keys[display_col] = (shadow_col, *existing_sources)

        def _first_nonempty(source: dict, *keys: str, default: str = "") -> str:
            for key in keys:
                value = _pick_first(source, key, default="")
                if value:
                    return value
            return default

        def _first_present(source: dict, *keys: str, default=""):
            for key in keys:
                value = _row_value_by_key(source, key, default=None)
                if value not in (None, ""):
                    try:
                        if pd.isna(value):
                            continue
                    except Exception:
                        pass
                    return value
            return default

        def _trace_display_text(source: dict) -> str:
            for key in visible_source_keys.get("tracelog", ("tracelog", "Tracelog")):
                value = source.get(key, "")
                try:
                    if value is None or pd.isna(value):
                        continue
                except Exception:
                    if value is None:
                        continue
                text = _repair_mojibake_text(str(value))
                text = text.replace("\r\n", "\n").replace("\r", "\n")
                text = "\n".join(line.rstrip() for line in text.split("\n")).strip()
                if text in {"...", "â€¦"}:
                    continue
                if text:
                    return text
            return ""

        def _looks_compact_preview(value: object) -> bool:
            text = _clean_cell_text(value)
            if not text:
                return False
            normalized = text.replace("…", "...").strip()
            if normalized in {"...", ".."}:
                return True
            return normalized.endswith("...") and len(normalized) <= 80

        def _extract_portal_action_map_from_metadata(source: dict) -> dict[str, str]:
            metadata_raw = _first_nonempty(source, "Bot_Metadata", "bot_metadata", default="")
            metadata_text = _clean_cell_text(metadata_raw)
            if not metadata_text:
                return {}
            try:
                payload = json.loads(metadata_text)
            except Exception:
                return {}
            action_map = payload.get("portal_action_map", {})
            if not isinstance(action_map, dict):
                return {}
            cleaned: dict[str, str] = {}
            for action_key in ("tra_lai_vb_col", "chuyen_xu_ly_col", "van_ban_tra_loi_col"):
                value = _clean_cell_text(action_map.get(action_key, ""))
                if value:
                    cleaned[action_key] = value
            return cleaned

        def _extract_reference_date_from_metadata(source: dict) -> date | None:
            metadata_raw = _first_nonempty(source, "Bot_Metadata", "bot_metadata", default="")
            metadata_text = _clean_cell_text(metadata_raw)
            if not metadata_text:
                return None
            try:
                payload = json.loads(metadata_text)
            except Exception:
                return None
            for key in ("time_scraped", "download_time"):
                raw_value = _clean_cell_text(payload.get(key, ""))
                if not raw_value:
                    continue
                iso_candidate = raw_value.replace("Z", "+00:00")
                try:
                    if re.match(r"^\d{4}-\d{2}-\d{2}", iso_candidate):
                        return datetime.fromisoformat(iso_candidate).date()
                except Exception:
                    pass
                try:
                    parsed = pd.to_datetime(raw_value, errors="coerce", dayfirst=False)
                    if pd.isna(parsed):
                        continue
                    return parsed.to_pydatetime().date()
                except Exception:
                    continue
            return None

        def _metadata_payload(source: dict) -> dict:
            metadata_raw = _first_nonempty(source, "Bot_Metadata", "bot_metadata", default="")
            metadata_text = _clean_cell_text(metadata_raw)
            if not metadata_text:
                return {}
            try:
                payload = json.loads(metadata_text)
            except Exception:
                return {}
            return payload if isinstance(payload, dict) else {}

        def _extract_path_from_excel_formulaish(raw_value: object) -> str:
            text = _clean_cell_text(raw_value)
            if not text:
                return ""
            match = re.search(r'HYPERLINK\("([^"]+)"', text, re.IGNORECASE)
            if match:
                text = match.group(1)
            text = text.strip().strip('"')
            if text.lower().startswith("file:///"):
                text = text[8:]
            if re.match(r"^[A-Za-z]:[\\/]", text) or text.startswith("\\\\"):
                return os.path.abspath(os.path.expanduser(os.path.expandvars(text)))
            return ""

        def _resolve_download_formula(source: dict) -> str:
            raw_download = _first_nonempty(
                source,
                "download_path",
                "file download",
                "Đường dẫn file lưu",
                "ÄÆ°á»ng dáº«n file lÆ°u",
                default="",
            )
            sanitized = _clean_cell_text(raw_download)
            if sanitized.lstrip().startswith("=") and "HYPERLINK(" in sanitized.upper():
                return sanitized
            direct_path = _extract_path_from_excel_formulaish(raw_download)
            if not direct_path:
                meta_payload = _metadata_payload(source)
                for key in ("file_path", "bundle_file_path"):
                    direct_path = _extract_path_from_excel_formulaish(meta_payload.get(key, ""))
                    if direct_path:
                        break
            if direct_path:
                safe_path = direct_path.replace('"', '""')
                return f'=HYPERLINK("{safe_path}", "Mở File")'
            if _normalize_text(sanitized) in {
                _normalize_text("Mở File"),
                _normalize_text("Mo File"),
            }:
                return ""
            return sanitized

        def _full_shadow_value(source: dict, display_col: str, fallback_value: object = "") -> str:
            norm_col = _normalize_text(display_col)
            if norm_col == _normalize_text("tracelog"):
                return _trace_display_text(source)
            if norm_col == _normalize_text("Văn bản trả lời"):
                return _first_nonempty(
                    source,
                    "__full_internal_van_ban_tra_loi",
                    "van_ban_tra_loi_col",
                    "Văn bản trả lời",
                    "Van ban tra loi",
                    default="" if fallback_value is None else str(fallback_value),
                )
            if norm_col == _normalize_text("Trả lại VB"):
                return _first_nonempty(
                    source,
                    "tra_lai_vb_col",
                    "Trả lại VB",
                    default="" if fallback_value is None else str(fallback_value),
                )
            if norm_col == _normalize_text("Chuyển xử lý"):
                return _first_nonempty(
                    source,
                    "chuyen_xu_ly_col",
                    "Chuyển xử lý",
                    "Chuyển văn bản",
                    default="" if fallback_value is None else str(fallback_value),
                )
            if norm_col == _normalize_text("lý do kết thúc văn bản"):
                return _first_nonempty(
                    source,
                    "__full_internal_ly_do_ket_thuc_van_ban",
                    "lý do kết thúc văn bản",
                    "Lý do kết thúc văn bản",
                    default="" if fallback_value is None else str(fallback_value),
                )
            return "" if fallback_value is None else str(fallback_value)

        def _parse_excel_date(value) -> date | None:
            text = _clean_cell_text(value)
            if not text:
                return None
            try:
                parsed = pd.to_datetime(text, errors="coerce", dayfirst=True)
                if pd.isna(parsed):
                    return None
                return parsed.to_pydatetime().date()
            except Exception:
                return None

        def _build_deadline_display_from_pair(
            *,
            received_value,
            deadline_value,
            color_hint: str = "",
            reference_date: date | None = None,
        ) -> tuple[str, int | None]:
            fallback_display, fallback_days = _parse_deadline_days(
                deadline_value,
                color_hint,
                reference_date=reference_date,
            )
            received_date = _parse_excel_date(received_value)
            deadline_date = _parse_excel_date(deadline_value)
            if not received_date or not deadline_date:
                return fallback_display, fallback_days

            span_days = (deadline_date - received_date).days
            base_deadline_text = deadline_date.strftime("%d/%m/%Y")
            if span_days >= 0:
                span_text = f"con {span_days} ngay"
            else:
                span_text = f"qua han {abs(span_days)} ngay"
            if base_deadline_text:
                display = f"{base_deadline_text} | {span_text}"
            else:
                display = span_text

            color_label = _classify_portal_color(color_hint, display)
            if color_label and color_label not in display:
                display = f"{color_label} | {display}"
            return display, span_days

        hidden_cols = [
            "deadline_days_display",
            "ngay_van_ban_col",
            "download_path",
            "portal_missing_consecutive_runs",
            "portal_missing_last_status",
            "portal_missing_threshold_runs",
            "status",
            "tridrecord",
            "flyid",
            "Bot_Metadata",
            "page_scraped",
            "page_row_index",
            "raw_row_order",
            "han_xu_ly_color_raw",
            "portal_deadline_color_raw",
            "portal_color_label",
            "_sort_priority",
            "_sort_deadline_days",
            "_sort_agency",
            "_duplicate_exact_key",
            "_duplicate_cluster_key",
            "_duplicate_fields",
            "_duplicate_any",
            "__full_internal_tracelog",
        ]
        for shadow_col in compact_display_shadows.values():
            if shadow_col not in hidden_cols:
                hidden_cols.append(shadow_col)
        output_columns = list(visible_columns)
        for col in hidden_cols:
            if col not in output_columns:
                output_columns.append(col)
        logger.info(
            "[ExcelExport] column plan path=%s visible_cols=%s hidden_cols=%s output_cols=%s",
            file_path,
            len(visible_columns),
            len(hidden_cols),
            len(output_columns),
        )
        processed_logic_rules = _processed_sheet_logic_rules()
        strict_processed_only = bool(processed_logic_rules.get("strict_processed_only", True))
        allow_missing_move = bool(processed_logic_rules.get("allow_missing_move", False))
        missing_move_threshold_runs = int(
            processed_logic_rules.get("missing_move_threshold_runs", 3)
        )

        def _row_metadata_dict(row_data: dict) -> dict:
            raw = row_data.get("Bot_Metadata", row_data.get("bot_metadata", "{}"))
            if isinstance(raw, dict):
                return dict(raw)
            try:
                parsed = json.loads(str(raw or "{}"))
                return dict(parsed) if isinstance(parsed, dict) else {}
            except Exception:
                return {}

        def _append_short_trace(previous: object, stage: str, message: str) -> str:
            old_text = _clean_cell_text(previous)
            stamp = datetime.now().strftime("%d-%m %H:%M")
            line = f"[{stamp}] {stage} - {message}".strip()
            if not old_text:
                return line
            if line in old_text:
                return old_text
            return f"{old_text}\n\n{line}"

        standardized_data = []
        for r in data:
            action_map_from_metadata = _extract_portal_action_map_from_metadata(r)
            metadata_reference_date = _extract_reference_date_from_metadata(r)
            if action_map_from_metadata:
                action_aliases = {
                    "tra_lai_vb_col": ("tra_lai_vb_col", "Trả lại VB", "Tra lai VB"),
                    "chuyen_xu_ly_col": (
                        "chuyen_xu_ly_col",
                        "chuyen_van_ban_col",
                        "Chuyển xử lý",
                        "Chuyển văn bản",
                        "Chuyen xu ly",
                    ),
                    "van_ban_tra_loi_col": (
                        "van_ban_tra_loi_col",
                        "Văn bản trả lời",
                        "Van ban tra loi",
                    ),
                }
                for action_key, action_value in action_map_from_metadata.items():
                    current_value = _first_nonempty(
                        r,
                        *action_aliases.get(action_key, (action_key,)),
                        default="",
                    )
                    if not _clean_cell_text(current_value) or _looks_compact_preview(current_value):
                        r[action_key] = action_value

            portal_color_hint = _first_nonempty(
                r,
                "han_xu_ly_color_raw",
                "portal_deadline_color_raw",
                "portal_color_label",
                "portal_color_raw",
                "portal_cell_color",
                "portal_row_color",
                "portal_color_class",
                default="",
            )
            received_value = _first_nonempty(
                r,
                "ngay_den_col",
                "ngay_den",
                "Ngày đến",
                "ngày đến",
                "NgÃ y Ä‘áº¿n",
                "ngÃ y Ä‘áº¿n",
                default="",
            )
            deadline_raw_value = _first_nonempty(
                r,
                "han_xu_ly_col",
                "han_xu_ly",
                "Hạn xử lý",
                "hạn xử lý",
                "Háº¡n xá»­ lÃ½",
                "háº¡n xá»­ lÃ½",
                default="",
            )
            deadline_display, deadline_days = _build_deadline_display_from_pair(
                received_value=received_value,
                deadline_value=deadline_raw_value,
                color_hint=portal_color_hint,
                reference_date=metadata_reference_date,
            )
            new_row = {}
            for col_name in visible_columns:
                if col_name == "STT":
                    new_row[col_name] = _first_nonempty(r, "stt", "STT", default="")
                elif col_name == "Record ID":
                    new_row[col_name] = _first_nonempty(r, "Record_ID", "record_id", default="")
                elif col_name == "tracelog":
                    new_row[col_name] = _trace_display_text(r)
                else:
                    new_row[col_name] = _first_nonempty(
                        r,
                        *visible_source_keys.get(col_name, ()),
                        default="",
                    )

            new_row["hạn xử lý"] = deadline_display
            new_row["deadline_days_display"] = (
                str(deadline_days) if deadline_days is not None else deadline_display
            )
            inferred_form = infer_document_form_from_record({**r, **new_row})
            if inferred_form:
                new_row["Hình thức"] = inferred_form
                r["hinh_thuc_col"] = inferred_form
            new_row["han_xu_ly_color_raw"] = _first_nonempty(
                r, "han_xu_ly_color_raw", "portal_deadline_color_raw", default=portal_color_hint
            )
            new_row["portal_deadline_color_raw"] = new_row["han_xu_ly_color_raw"]
            new_row["portal_color_label"] = _classify_portal_color(
                new_row["han_xu_ly_color_raw"], new_row["hạn xử lý"]
            )
            new_row["ngay_van_ban_col"] = _first_nonempty(
                r,
                "ngay_van_ban_col",
                "ngay_van_ban",
                "Ngày ban hành",
                "ngày ban hành",
                "NgÃ y ban hÃ nh",
                default="",
            )
            new_row["download_path"] = _resolve_download_formula(r)
            missing_meta = _row_metadata_dict(r)
            missing_count_value = int(missing_meta.get("portal_missing_consecutive_runs", 0) or 0)
            missing_last_status = _clean_cell_text(missing_meta.get("portal_missing_last_status", ""))
            missing_threshold_value = int(
                missing_meta.get("portal_missing_threshold_runs", missing_move_threshold_runs)
                or missing_move_threshold_runs
            )
            new_row["portal_missing_consecutive_runs"] = missing_count_value
            new_row["portal_missing_last_status"] = missing_last_status
            new_row["portal_missing_threshold_runs"] = missing_threshold_value
            if missing_count_value > 0 and missing_last_status == "retained_missing_from_current_scrape":
                hold_trace = (
                    f"MISSING HOLD | portal missing {missing_count_value}/{missing_threshold_value} "
                    f"| waiting threshold before move"
                )
                trace_with_hold = _append_short_trace(r.get("tracelog", ""), "EXPORT", hold_trace)
                r["tracelog"] = trace_with_hold
                r["__full_internal_tracelog"] = trace_with_hold
            delete_data_value = _first_nonempty(
                r,
                "delete_data",
                "xoa_du_lieu",
                "Xoá dữ liệu",
                "Xóa dữ liệu",
                "XoÃ¡ dá»¯ liá»‡u",
                "XÃ³a dá»¯ liá»‡u",
                default="",
            )
            new_row["Xoá dữ liệu"] = normalize_checkbox_display(delete_data_value)
            new_row["status"] = _first_present(r, "status", default="")
            new_row["tridrecord"] = _first_present(r, "tridrecord", default="")
            new_row["flyid"] = _first_present(r, "flyid", default="")
            new_row["Bot_Metadata"] = _first_present(r, "Bot_Metadata", default="")
            new_row["page_scraped"] = _first_present(r, "page_scraped", default="")
            new_row["page_row_index"] = _first_present(r, "page_row_index", default="")
            new_row["raw_row_order"] = _first_present(r, "raw_row_order", default="")
            for display_col, shadow_col in compact_display_shadows.items():
                shadow_value = _full_shadow_value(r, display_col, new_row.get(display_col, ""))
                new_row[shadow_col] = "" if shadow_value is None else str(shadow_value)
            new_row["_sort_priority"] = _priority_rank(r)
            new_row["_sort_deadline_days"] = deadline_days if deadline_days is not None else 999999
            new_row["_sort_agency"] = _normalize_text(r.get("don_vi_ban_hanh_col", ""))
            new_row["_duplicate_exact_key"] = _duplicate_exact_key(r)
            new_row["_duplicate_cluster_key"] = ""
            new_row["_duplicate_fields"] = ""
            standardized_data.append(new_row)

        df_new = pd.DataFrame(standardized_data)
        df_new = _repair_business_fields_from_manifests(df_new, file_path)
        df_new = _repair_business_fields_from_excel_history(df_new, file_path)
        _check_soft_stop_requested_from_env(
            phase="Excel export build dataframe",
            detail=f"{os.path.basename(file_path)} | standardized_rows={len(df_new)}",
            current=len(df_new),
            total=max(len(df_new), 1),
        )
        logger.info(
            "[ExcelExport] standardized path=%s source_rows=%s standardized_rows=%s standardized_cols=%s",
            file_path,
            len(data),
            len(df_new),
            len(df_new.columns),
        )

        if df_new.empty:
            notify_user("KhÃƒÂ´ng cÃƒÂ³ dÃ¡Â»Â¯ liÃ¡Â»â€¡u mÃ¡Â»â€ºi Ã„â€˜Ã¡Â»Æ’ xuÃ¡ÂºÂ¥t Excel.", "WARNING")
            return

        processed_sheet_name = "VB_da_xu_ly"
        processed_marker_col = "BOT_tu_xu_ly"
        current_rows = [dict(row) for row in df_new.to_dict(orient="records")]
        active_match_cols = list(_DUPLICATE_VISIBLE_FIELDS)

        def _excel_row_key(row_data: dict) -> str:
            return "|".join(
                _normalize_text(_pick_first(row_data, col, default=""))
                for col in active_match_cols
            )

        def _active_identity_candidates(row_data: dict) -> list[str]:
            so_den = _normalize_text(
                _pick_first(row_data, "Số đến", "so_den", "so_den_col", default="")
            )
            so_ky_hieu = _normalize_text(
                _pick_first(
                    row_data,
                    "ký hiệu",
                    "so_ky_hieu_col",
                    "so_ky_hieu",
                    "Số ký hiệu",
                    default="",
                )
            )
            agency = _normalize_text(
                _pick_first(
                    row_data,
                    "cơ quan ban hành",
                    "don_vi_ban_hanh_col",
                    "Cơ quan ban hành",
                    default="",
                )
            )
            tridrecord = _normalize_text(_pick_first(row_data, "tridrecord", default=""))
            flyid = _normalize_text(_pick_first(row_data, "flyid", default=""))
            record_id = _normalize_text(
                _pick_first(row_data, "Record ID", "Record_ID", default="")
            )

            candidates: list[str] = []
            if so_den and so_ky_hieu:
                candidates.append(f"biz2|{so_den}|{so_ky_hieu}")
                if agency:
                    candidates.append(f"biz3|{so_den}|{so_ky_hieu}|{agency}")
            if not candidates and tridrecord:
                candidates.append(f"trid|{tridrecord}")
            if not candidates and flyid and flyid != tridrecord:
                candidates.append(f"fly|{flyid}")
            if not candidates and record_id:
                candidates.append(f"record_only|{record_id}")
            return list(dict.fromkeys(candidate for candidate in candidates if candidate))

        def _processed_row_key(row_data: dict) -> str:
            candidate_keys = _active_identity_candidates(row_data)
            if candidate_keys:
                return candidate_keys[0]
            key = _excel_row_key(row_data)
            if key:
                return key
            return _normalize_text(_pick_first(row_data, "Record ID", "Record_ID", default=""))

        def _is_bot_managed_row(row_data: dict) -> bool:
            return any(
                _clean_cell_text(row_data.get(field))
                for field in (
                    "Record ID",
                    "Record_ID",
                    "Bot_Metadata",
                    "download_path",
                    "tracelog",
                )
            )

        def _cell_text_by_aliases(row_data: dict, *aliases: str) -> str:
            return _clean_cell_text(_first_nonempty(row_data, *aliases, default=""))

        def _is_affirmative_processing_token(value: object) -> bool:
            text = _normalize_text(value)
            if not text:
                return False
            return text not in {
                _normalize_text("khong"),
                _normalize_text("không"),
                _normalize_text("none"),
                _normalize_text("false"),
                _normalize_text("0"),
                _normalize_text("no"),
            }

        def _has_processed_business_signal(row_data: dict, *, include_reply: bool = False) -> bool:
            end_reason = _cell_text_by_aliases(
                row_data,
                "ly_do_ket_thuc_vb_col",
                "lý do kết thúc văn bản",
                "Lý do kết thúc văn bản",
            )
            if end_reason:
                return True
            if _is_affirmative_processing_token(
                _cell_text_by_aliases(row_data, "tra_lai_vb_col", "Trả lại VB", "Tra lai VB")
            ):
                return True
            if _is_affirmative_processing_token(
                _cell_text_by_aliases(
                    row_data,
                    "chuyen_xu_ly_col",
                    "Chuyển xử lý",
                    "Chuyển văn bản",
                    "chuyen_van_ban_col",
                )
            ):
                return True
            if include_reply:
                reply_text = _cell_text_by_aliases(
                    row_data,
                    "van_ban_tra_loi_col",
                    "Văn bản trả lời",
                    "Van ban tra loi",
                    "__full_internal_van_ban_tra_loi",
                )
                if reply_text and _normalize_text(reply_text) not in {
                    _normalize_text("khong"),
                    _normalize_text("không"),
                    _normalize_text("none"),
                }:
                    return True
            return False

        def _write_row_metadata(row_data: dict, metadata: dict) -> None:
            clean_meta = dict(metadata or {})
            row_data["Bot_Metadata"] = json.dumps(clean_meta, ensure_ascii=False)

        def _set_missing_move_state(
            row_data: dict,
            *,
            missing_count: int,
            last_status: str,
        ) -> dict:
            row_copy = dict(row_data)
            meta = _row_metadata_dict(row_copy)
            meta["portal_missing_consecutive_runs"] = max(0, int(missing_count))
            meta["portal_missing_last_status"] = str(last_status or "").strip()
            meta["portal_missing_threshold_runs"] = int(missing_move_threshold_runs)
            meta["processed_sheet_logic_mode"] = (
                "strict_processed_only"
                if strict_processed_only and not allow_missing_move
                else "allow_missing_move"
                if allow_missing_move
                else "business_signal_only"
            )
            meta["portal_missing_updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            _write_row_metadata(row_copy, meta)
            row_copy["portal_missing_consecutive_runs"] = int(missing_count)
            row_copy["portal_missing_last_status"] = str(last_status or "").strip()
            row_copy["portal_missing_threshold_runs"] = int(missing_move_threshold_runs)
            return row_copy

        def _row_quality_key(row_data: dict) -> tuple:
            metadata = _row_metadata_dict(row_data)
            missing_count_raw = metadata.get(
                "portal_missing_consecutive_runs",
                row_data.get("portal_missing_consecutive_runs", 0),
            )
            try:
                missing_count = max(0, int(missing_count_raw or 0))
            except Exception:
                missing_count = 0
            completeness = sum(
                1
                for value in (
                    _pick_first(row_data, "Số đến", "so_den", "so_den_col", default=""),
                    _pick_first(
                        row_data,
                        "ký hiệu",
                        "so_ky_hieu_col",
                        "so_ky_hieu",
                        "Số ký hiệu",
                        default="",
                    ),
                    _pick_first(row_data, "trích yếu", "trich_yeu_col", default=""),
                    _pick_first(
                        row_data,
                        "cơ quan ban hành",
                        "don_vi_ban_hanh_col",
                        "Cơ quan ban hành",
                        default="",
                    ),
                    _pick_first(row_data, "ngày đến", "ngay_den_col", default=""),
                    _pick_first(row_data, "Hình thức", "hinh_thuc_col", default=""),
                )
                if _clean_cell_text(value)
            )
            present_status = 1 if _normalize_text(
                metadata.get(
                    "portal_missing_last_status",
                    row_data.get("portal_missing_last_status", ""),
                )
            ) == _normalize_text("present_in_current_scrape") else 0
            has_download = 1 if _clean_cell_text(
                _first_nonempty(
                    row_data,
                    "download_path",
                    "file download",
                    "Đường dẫn file lưu",
                    default="",
                )
            ) else 0
            has_portal_id = 1 if _clean_cell_text(
                _first_nonempty(row_data, "tridrecord", "flyid", default="")
            ) else 0
            has_record_id = 1 if _clean_cell_text(
                _first_nonempty(row_data, "Record ID", "Record_ID", default="")
            ) else 0
            trace_length = len(
                _clean_cell_text(
                    _first_nonempty(
                        row_data,
                        "__full_internal_tracelog",
                        "tracelog",
                        default="",
                    )
                )
            )
            return (
                completeness,
                present_status,
                -missing_count,
                has_download,
                has_portal_id,
                has_record_id,
                trace_length,
            )

        def _merge_missing_values(primary_row: dict, fallback_row: dict) -> dict:
            if _row_quality_key(fallback_row) > _row_quality_key(primary_row):
                primary_row, fallback_row = fallback_row, primary_row
            merged = dict(fallback_row or {})
            merged.update(primary_row or {})
            for key, value in (fallback_row or {}).items():
                normalized_key = _normalize_text(key)
                cleaned_value = _clean_cell_text(value)
                if normalized_key in {
                    _normalize_text("download_path"),
                    _normalize_text("file download"),
                    _normalize_text("Đường dẫn file lưu"),
                } and _normalize_text(cleaned_value) in {
                    _normalize_text("Mở File"),
                    _normalize_text("Mo File"),
                }:
                    continue
                current_value = _clean_cell_text(merged.get(key))
                if not current_value and cleaned_value:
                    merged[key] = value
                elif (
                    cleaned_value
                    and normalized_key
                    in {
                        _normalize_text("tracelog"),
                        _normalize_text("__full_internal_tracelog"),
                        _normalize_text("Bot_Metadata"),
                    }
                    and len(cleaned_value) > len(current_value)
                ):
                    merged[key] = value
            return merged

        def _add_internal_defaults(row_data: dict, key_hint: str = "") -> dict:
            row = dict(row_data or {})
            row.setdefault("_sort_priority", 999999)
            row.setdefault("_sort_deadline_days", 999999)
            row.setdefault("_sort_agency", _normalize_text(row.get("cơ quan ban hành", "")))
            row.setdefault("_duplicate_exact_key", key_hint or _excel_row_key(row))
            row.setdefault("_duplicate_cluster_key", "")
            row.setdefault("_duplicate_fields", "")
            row.setdefault("_duplicate_any", False)
            return row

        def _exact_export_row_dedupe_key(row_data: dict) -> str:
            parts = [
                _pick_first(row_data, "Record ID", "Record_ID", default=""),
                _pick_first(row_data, "tridrecord", default=""),
                _pick_first(row_data, "flyid", default=""),
                _pick_first(row_data, "Số đến", "so_den", "so_den_col", default=""),
                _pick_first(row_data, "Hình thức", "hinh_thuc_col", default=""),
                _pick_first(row_data, "ký hiệu", "so_ky_hieu_col", "so_ky_hieu", default=""),
                _pick_first(row_data, "trích yếu", "trich_yeu_col", default=""),
                _pick_first(
                    row_data,
                    "cơ quan ban hành",
                    "don_vi_ban_hanh_col",
                    default="",
                ),
                _pick_first(row_data, "ngày đến", "ngay_den_col", default=""),
            ]
            normalized_parts = [_normalize_text(part) for part in parts]
            if not any(normalized_parts):
                return ""
            return "|".join(normalized_parts)

        def _dedupe_export_rows(rows: list[dict], *, label: str) -> list[dict]:
            deduped_rows: list[dict] = []
            seen_keys: dict[str, int] = {}
            removed_count = 0
            for raw_row in rows or []:
                normalized_row = _add_internal_defaults(dict(raw_row or {}))
                dedupe_key = _exact_export_row_dedupe_key(normalized_row)
                if not dedupe_key:
                    dedupe_key = _processed_row_key(normalized_row)
                if dedupe_key and dedupe_key in seen_keys:
                    existing_idx = seen_keys[dedupe_key]
                    merged_row = _merge_missing_values(deduped_rows[existing_idx], normalized_row)
                    deduped_rows[existing_idx] = _add_internal_defaults(
                        merged_row,
                        key_hint=_processed_row_key(merged_row),
                    )
                    removed_count += 1
                    continue
                if dedupe_key:
                    seen_keys[dedupe_key] = len(deduped_rows)
                deduped_rows.append(normalized_row)
            if removed_count:
                logger.info(
                    "[ExcelExport] exact-row dedupe label=%s before=%s after=%s removed=%s",
                    label,
                    len(rows or []),
                    len(deduped_rows),
                    removed_count,
                )
            return deduped_rows

        def _collapse_rows_by_identity(rows: list[dict], *, label: str) -> list[dict]:
            collapsed_rows: list[dict] = []
            candidate_sets: list[set[str]] = []
            merged_count = 0
            for raw_row in rows or []:
                normalized_row = _add_internal_defaults(dict(raw_row or {}))
                row_candidates = set(_active_identity_candidates(normalized_row))
                match_idx = None
                if row_candidates:
                    for idx, existing_candidates in enumerate(candidate_sets):
                        if row_candidates & existing_candidates:
                            match_idx = idx
                            break
                if match_idx is None:
                    collapsed_rows.append(normalized_row)
                    candidate_sets.append(set(row_candidates))
                    continue
                merged_row = _merge_missing_values(collapsed_rows[match_idx], normalized_row)
                merged_row = _add_internal_defaults(
                    merged_row,
                    key_hint=_processed_row_key(merged_row),
                )
                collapsed_rows[match_idx] = merged_row
                candidate_sets[match_idx].update(row_candidates)
                candidate_sets[match_idx].update(_active_identity_candidates(merged_row))
                merged_count += 1
            if merged_count:
                logger.info(
                    "[ExcelExport] identity collapse label=%s before=%s after=%s merged=%s",
                    label,
                    len(rows or []),
                    len(collapsed_rows),
                    merged_count,
                )
            return collapsed_rows

        file_exists = os.path.exists(file_path)

        def _quarantine_corrupt_excel_file(reason: str) -> str:
            nonlocal file_exists
            if not os.path.exists(file_path):
                file_exists = False
                return ""
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_path = f"{file_path}.corrupt_{ts}"
            try:
                os.replace(file_path, backup_path)
                notify_user(
                    f"PhÃ¡t hiá»‡n file Excel lá»—i ({reason}). ÄÃ£ backup: {os.path.basename(backup_path)}",
                    "WARNING",
                )
                logger.warning(
                    "[ExcelExport] quarantined corrupt workbook: src=%s backup=%s reason=%s",
                    file_path,
                    backup_path,
                    reason,
                )
            except Exception as move_exc:
                logger.warning(
                    "[ExcelExport] cannot backup corrupt workbook, will try remove: %s",
                    move_exc,
                )
                try:
                    os.remove(file_path)
                    notify_user(
                        "PhÃ¡t hiá»‡n file Excel lá»—i vÃ  Ä‘Ã£ xÃ³a file há»ng Ä‘á»ƒ ghi má»›i.",
                        "WARNING",
                    )
                except Exception as remove_exc:
                    logger.warning(
                        "[ExcelExport] cannot remove corrupt workbook: %s",
                        remove_exc,
                    )
            file_exists = False
            return backup_path

        if file_exists and not zipfile.is_zipfile(file_path):
            _quarantine_corrupt_excel_file("not_zip_signature")

        existing_active_rows: list[dict] = []
        existing_processed_rows: list[dict] = []
        if file_exists:
            try:
                _check_soft_stop_requested_from_env(
                    phase="Excel export read old master",
                    detail=f"{os.path.basename(file_path)} | loading existing workbook",
                )
                df_old = read_excel_sheet_with_header_scan(file_path, sheet_name="Daily_Tasks")
                df_old = df_old.rename(columns=lambda col: _canonical_excel_column_name(col) or _clean_cell_text(col))
                df_old = _collapse_duplicate_excel_columns(df_old)
                df_old = _repair_business_fields_from_manifests(df_old, file_path)
                df_old = _repair_business_fields_from_excel_history(df_old, file_path)
                existing_active_rows = df_old.to_dict(orient="records")
                try:
                    df_old_processed = pd.read_excel(
                        file_path, sheet_name=processed_sheet_name, engine="openpyxl"
                    )
                    df_old_processed = df_old_processed.rename(
                        columns=lambda col: _canonical_excel_column_name(col) or _clean_cell_text(col)
                    )
                    df_old_processed = _collapse_duplicate_excel_columns(df_old_processed)
                    df_old_processed = _repair_business_fields_from_manifests(
                        df_old_processed,
                        file_path,
                    )
                    df_old_processed = _repair_business_fields_from_excel_history(
                        df_old_processed,
                        file_path,
                    )
                    existing_processed_rows = df_old_processed.to_dict(orient="records")
                except Exception:
                    existing_processed_rows = []
                notify_user(f"ÄÃ£ náº¡p file Master cÅ©: {len(existing_active_rows)} dÃ²ng", "INFO")
                _check_soft_stop_requested_from_env(
                    phase="Excel export old master loaded",
                    detail=f"{os.path.basename(file_path)} | loaded_rows={len(existing_active_rows)}",
                    current=len(existing_active_rows),
                    total=max(len(existing_active_rows), 1),
                )
            except STCSoftStopRequested:
                raise
            except Exception as e:
                notify_user(
                    f"KhÃ´ng thá»ƒ Ä‘á»c file Master cÅ© (sáº½ ghi Ä‘Ã¨ file má»›i): {e}",
                    "WARNING",
                )
        logger.info(
            "[ExcelExport] existing workbook path=%s exists=%s active_rows=%s processed_rows=%s",
            file_path,
            file_exists,
            len(existing_active_rows),
            len(existing_processed_rows),
        )
        existing_active_rows = _dedupe_export_rows(
            existing_active_rows,
            label="existing_active_rows",
        )
        existing_processed_rows = _dedupe_export_rows(
            existing_processed_rows,
            label="existing_processed_rows",
        )
        current_rows = _dedupe_export_rows(current_rows, label="current_rows")
        existing_active_rows = _collapse_rows_by_identity(
            existing_active_rows,
            label="existing_active_rows",
        )
        existing_processed_rows = _collapse_rows_by_identity(
            existing_processed_rows,
            label="existing_processed_rows",
        )
        current_rows = _collapse_rows_by_identity(current_rows, label="current_rows")

        current_key_index: dict[str, int] = {}
        for idx, row in enumerate(current_rows):
            for key in _active_identity_candidates(row):
                current_key_index.setdefault(key, idx)

        moved_rows: list[dict] = []
        manual_rows: list[dict] = []
        dropped_manual_active_rows = 0
        dropped_missing_active_rows = 0
        for old_row in existing_active_rows:
            old_row = _add_internal_defaults(old_row)
            old_keys = _active_identity_candidates(old_row)
            if not _is_bot_managed_row(old_row):
                if preserve_missing_active_rows:
                    manual_rows.append(old_row)
                else:
                    dropped_manual_active_rows += 1
                continue
            matched_idx = next(
                (current_key_index[key] for key in old_keys if key in current_key_index),
                None,
            )
            if matched_idx is not None:
                idx = matched_idx
                merged_row = _merge_missing_values(current_rows[idx], old_row)
                current_rows[idx] = _set_missing_move_state(
                    merged_row,
                    missing_count=0,
                    last_status="present_in_current_scrape",
                )
                for key in _active_identity_candidates(current_rows[idx]):
                    current_key_index.setdefault(key, idx)
            else:
                missing_row = dict(old_row)
                old_meta = _row_metadata_dict(missing_row)
                missing_count = int(old_meta.get("portal_missing_consecutive_runs", 0) or 0) + 1
                can_move_by_missing = (
                    allow_missing_move
                    and not strict_processed_only
                    and missing_count >= missing_move_threshold_runs
                )
                if _has_processed_business_signal(missing_row, include_reply=False):
                    if not _clean_cell_text(missing_row.get(processed_marker_col)):
                        missing_row[processed_marker_col] = (
                            "Tự động chuyển vì có dấu hiệu đã xử lý nghiệp vụ và không còn trong dữ liệu scrape mới."
                        )
                    moved_rows.append(
                        _add_internal_defaults(
                            _set_missing_move_state(
                                missing_row,
                                missing_count=missing_count,
                                last_status="moved_by_business_signal",
                            ),
                            key_hint=_processed_row_key(missing_row),
                        )
                    )
                elif can_move_by_missing:
                    if not _clean_cell_text(missing_row.get(processed_marker_col)):
                        missing_row[processed_marker_col] = (
                            f"Tự động chuyển vì mất khỏi portal {missing_count} lần scrape liên tiếp."
                        )
                    moved_rows.append(
                        _add_internal_defaults(
                            _set_missing_move_state(
                                missing_row,
                                missing_count=missing_count,
                                last_status="moved_by_missing_threshold",
                            ),
                            key_hint=_processed_row_key(missing_row),
                        )
                    )
                else:
                    if preserve_missing_active_rows:
                        hold_trace = (
                            f"MISSING HOLD | portal missing {missing_count}/{missing_move_threshold_runs} "
                            f"| waiting threshold before move"
                        )
                        appended_trace = _append_short_trace(
                            missing_row.get("tracelog", ""),
                            "EXPORT",
                            hold_trace,
                        )
                        missing_row["tracelog"] = appended_trace
                        missing_row["__full_internal_tracelog"] = appended_trace
                        current_rows.append(
                            _add_internal_defaults(
                                _set_missing_move_state(
                                    _merge_missing_values(missing_row, {}),
                                    missing_count=missing_count,
                                    last_status="retained_missing_from_current_scrape",
                                ),
                                key_hint=_processed_row_key(missing_row),
                            )
                        )
                    else:
                        dropped_missing_active_rows += 1

        if manual_rows:
            current_rows.extend(manual_rows)
        if dropped_manual_active_rows or dropped_missing_active_rows:
            logger.info(
                "[ExcelExport] stale active rows dropped path=%s manual=%s missing=%s preserve_missing_active_rows=%s",
                file_path,
                dropped_manual_active_rows,
                dropped_missing_active_rows,
                preserve_missing_active_rows,
            )

        retained_active_rows: list[dict] = []
        auto_processed_rows: list[dict] = []
        for row in current_rows:
            row = _add_internal_defaults(row)
            if _has_processed_business_signal(row, include_reply=False):
                processed_row = dict(row)
                if not _clean_cell_text(processed_row.get(processed_marker_col)):
                    processed_row[processed_marker_col] = (
                        "Tự động chuyển vì dòng có dấu hiệu đã xử lý nghiệp vụ."
                    )
                auto_processed_rows.append(
                    _add_internal_defaults(
                        _set_missing_move_state(
                            processed_row,
                            missing_count=0,
                            last_status="moved_from_active_by_business_signal",
                        ),
                        key_hint=_processed_row_key(processed_row),
                    )
                )
            else:
                retained_active_rows.append(
                    _set_missing_move_state(
                        row,
                        missing_count=int(
                            _row_metadata_dict(row).get("portal_missing_consecutive_runs", 0) or 0
                        ),
                        last_status=_row_metadata_dict(row).get(
                            "portal_missing_last_status", "active_retained"
                        )
                        or "active_retained",
                    )
                )
        current_rows = _collapse_rows_by_identity(
            retained_active_rows,
            label="retained_active_rows",
        )

        processed_rows: list[dict] = []
        processed_seen: set[str] = set()
        for row in existing_processed_rows + moved_rows + auto_processed_rows:
            normalized_row = _add_internal_defaults(dict(row), key_hint=_processed_row_key(row))
            if not _clean_cell_text(normalized_row.get(processed_marker_col)):
                normalized_row[processed_marker_col] = "ÄÃ£ cÃ³ sáºµn trong sheet VB Ä‘Ã£ xá»­ lÃ½."
            p_key = _processed_row_key(normalized_row)
            if p_key and p_key in processed_seen:
                continue
            if p_key:
                processed_seen.add(p_key)
            processed_rows.append(normalized_row)
        processed_rows = _collapse_rows_by_identity(processed_rows, label="processed_rows")

        df_combined = pd.DataFrame(current_rows)
        df_combined = df_combined.rename(
            columns=lambda col: _canonical_excel_column_name(col) or _clean_cell_text(col)
        )
        df_combined = _collapse_duplicate_excel_columns(df_combined)
        if "Xoá dữ liệu" in df_combined.columns:
            df_combined["Xoá dữ liệu"] = df_combined["Xoá dữ liệu"].map(normalize_checkbox_display)

        removed_legacy_columns = {"Số ngày xử lý", "Sá»‘ ngÃ y xá»­ lÃ½", "SÃ¡Â»â€˜ ngÃƒÂ y xÃ¡Â»Â­ lÃƒÂ½"}
        preserved_extra_columns = [
            c
            for c in df_combined.columns
            if c not in output_columns and c != "delete_data" and c not in removed_legacy_columns
        ]
        if preserved_extra_columns:
            output_columns.extend(preserved_extra_columns)

        df_combined = df_combined.reindex(columns=output_columns, fill_value="")
        if "Xoá dữ liệu" in df_combined.columns:
            df_combined["Xoá dữ liệu"] = df_combined["Xoá dữ liệu"].map(normalize_checkbox_display)

        if processed_rows:
            processed_columns = list(output_columns)
            for row in processed_rows:
                for col_name in row.keys():
                    if col_name == "delete_data":
                        continue
                    if col_name in {"Số ngày xử lý", "Sá»‘ ngÃ y xá»­ lÃ½", "SÃ¡Â»â€˜ ngÃƒÂ y xÃ¡Â»Â­ lÃƒÂ½"}:
                        continue
                    if col_name not in processed_columns:
                        processed_columns.append(col_name)
            if processed_marker_col not in processed_columns:
                processed_columns.append(processed_marker_col)
            processed_columns = list(
                dict.fromkeys(
                    (_canonical_excel_column_name(col_name) or _clean_cell_text(col_name))
                    for col_name in processed_columns
                    if (_canonical_excel_column_name(col_name) or _clean_cell_text(col_name))
                )
            )
            df_processed = pd.DataFrame(processed_rows).reindex(
                columns=processed_columns, fill_value=""
            )
        else:
            processed_columns = list(output_columns)
            if processed_marker_col not in processed_columns:
                processed_columns.append(processed_marker_col)
            processed_columns = list(
                dict.fromkeys(
                    (_canonical_excel_column_name(col_name) or _clean_cell_text(col_name))
                    for col_name in processed_columns
                    if (_canonical_excel_column_name(col_name) or _clean_cell_text(col_name))
                )
            )
            df_processed = pd.DataFrame(columns=processed_columns)
        logger.info(
            "[ExcelExport] frame build path=%s active_rows=%s processed_rows=%s active_cols=%s processed_cols=%s extra_cols=%s",
            file_path,
            len(df_combined),
            len(df_processed),
            len(df_combined.columns),
            len(df_processed.columns),
            len(preserved_extra_columns),
        )

        df_processed = df_processed.rename(
            columns=lambda col: _canonical_excel_column_name(col) or _clean_cell_text(col)
        )
        df_processed = _collapse_duplicate_excel_columns(df_processed)
        df_processed = df_processed.reindex(columns=processed_columns, fill_value="")
        if "Xoá dữ liệu" in df_processed.columns:
            df_processed["Xoá dữ liệu"] = df_processed["Xoá dữ liệu"].map(
                normalize_checkbox_display
            )

        df_combined = _sanitize_excel_frame(df_combined)
        df_processed = _sanitize_excel_frame(df_processed)
        df_combined = _repair_download_columns_from_manifests(df_combined, file_path)
        df_processed = _repair_download_columns_from_manifests(df_processed, file_path)
        logger.info(
            "[ExcelExport] sanitized path=%s rows=%s processed_rows=%s cols=%s",
            file_path,
            len(df_combined),
            len(df_processed),
            len(df_combined.columns),
        )

        dup_source_cols = list(_DUPLICATE_VISIBLE_FIELDS)
        dup_counts: dict[str, dict[str, int]] = {}
        for c in dup_source_cols:
            if c in df_combined.columns:
                dup_counts[c] = (
                    df_combined[c]
                    .fillna("")
                    .map(_normalize_text)
                    .value_counts(dropna=False)
                    .to_dict()
                )
            else:
                dup_counts[c] = {}

        exact_counts = (
            df_combined["_duplicate_exact_key"].fillna("").value_counts(dropna=False).to_dict()
            if "_duplicate_exact_key" in df_combined.columns
            else {}
        )

        duplicate_fields = []
        duplicate_clusters = []
        duplicate_any = []
        for _, row in df_combined.iterrows():
            row_dict = row.to_dict()
            fields = []
            for c in dup_source_cols:
                norm_value = _normalize_text(row_dict.get(c, ""))
                if norm_value and dup_counts.get(c, {}).get(norm_value, 0) > 1:
                    fields.append(c)
            exact_key = row_dict.get("_duplicate_exact_key", "")
            exact_dup = exact_counts.get(exact_key, 0) > 1 if exact_key else False
            duplicate_any.append(bool(fields or exact_dup))
            duplicate_fields.append("; ".join(fields))
            cluster = ""
            for c in dup_source_cols:
                norm_value = _normalize_text(row_dict.get(c, ""))
                if norm_value and dup_counts.get(c, {}).get(norm_value, 0) > 1:
                    cluster = norm_value
                    break
            duplicate_clusters.append(cluster or exact_key)

        df_combined["_duplicate_fields"] = duplicate_fields
        df_combined["_duplicate_cluster_key"] = duplicate_clusters
        df_combined["_duplicate_any"] = duplicate_any

        sort_cols = [
            c
            for c in [
                "_sort_priority",
                "_sort_deadline_days",
                "_sort_agency",
                "_duplicate_cluster_key",
                "_duplicate_exact_key",
                "Record ID",
            ]
            if c in df_combined.columns
        ]
        if sort_cols:
            df_combined = df_combined.sort_values(by=sort_cols, kind="stable")
        logger.info(
            "[ExcelExport] duplicate/sort ready path=%s rows=%s sort_cols=%s",
            file_path,
            len(df_combined),
            sort_cols,
        )

        df_combined = df_combined.reset_index(drop=True)
        if "STT" in df_combined.columns:
            df_combined["STT"] = range(1, len(df_combined) + 1)
        df_processed = df_processed.reset_index(drop=True)
        if "STT" in df_processed.columns:
            df_processed["STT"] = range(1, len(df_processed) + 1)

        # 3. Ghi file an toÃ n (Atomic Write - Standard 7)
        daily_header_row = _DAILY_TASK_SUMMARY_ROWS + 1
        logger.info(
            "[ExcelExport] pre-writer path=%s rows=%s processed_rows=%s file_exists=%s",
            file_path,
            len(df_combined),
            len(df_processed),
            file_exists,
        )
        daily_format_snapshot = _safe_snapshot_user_excel_format("Daily_Tasks")
        processed_format_snapshot = _safe_snapshot_user_excel_format(processed_sheet_name)
        write_kwargs = {"engine": "openpyxl"}
        if file_exists:
            write_kwargs.update({"mode": "a", "if_sheet_exists": "replace"})

        logger.info(
            "[ExcelExport] writer start path=%s rows=%s processed_rows=%s file_exists=%s",
            file_path,
            len(df_combined),
            len(df_processed),
            file_exists,
        )
        _check_soft_stop_requested_from_env(
            phase="Excel export writer start",
            detail=(
                f"{os.path.basename(file_path)} | active_rows={len(df_combined)} | "
                f"processed_rows={len(df_processed)}"
            ),
            current=len(df_combined),
            total=max(len(df_combined), 1),
        )
        try:
            with pd.ExcelWriter(file_path, **write_kwargs) as writer:
                df_combined.to_excel(
                    writer,
                    sheet_name="Daily_Tasks",
                    index=False,
                    startrow=_DAILY_TASK_SUMMARY_ROWS,
                )
                df_processed.to_excel(writer, sheet_name=processed_sheet_name, index=False)
            logger.info("[ExcelExport] writer saved path=%s", file_path)
        except zipfile.BadZipFile:
            _quarantine_corrupt_excel_file("badzip_on_writer_open")
            with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
                df_combined.to_excel(
                    writer,
                    sheet_name="Daily_Tasks",
                    index=False,
                    startrow=_DAILY_TASK_SUMMARY_ROWS,
                )
                df_processed.to_excel(writer, sheet_name=processed_sheet_name, index=False)
            logger.info("[ExcelExport] writer saved after quarantine path=%s", file_path)
        except Exception as writer_exc:
            logger.exception("[ExcelExport] writer failed path=%s", file_path)
            fallback_path = f"{file_path}.fallback.xlsx"
            with pd.ExcelWriter(fallback_path, engine="openpyxl") as writer:
                df_combined.to_excel(
                    writer,
                    sheet_name="Daily_Tasks",
                    index=False,
                    startrow=_DAILY_TASK_SUMMARY_ROWS,
                )
                df_processed.to_excel(writer, sheet_name=processed_sheet_name, index=False)
            os.replace(fallback_path, file_path)
            logger.warning(
                "[ExcelExport] fallback writer saved path=%s reason=%s",
                file_path,
                writer_exc,
            )

        try:
            logger.info("[ExcelExport] formatting start path=%s", file_path)
            wb_format = openpyxl.load_workbook(file_path)

            from openpyxl.styles import Font, Alignment, Border, PatternFill, Side
            from openpyxl.worksheet.datavalidation import DataValidation
            from openpyxl.utils import get_column_letter

            color_rules = _excel_color_rules()
            mapped_side = Side(
                border_style="medium",
                color=_safe_hex_color(color_rules.get("mapped_border"), "000000"),
            )
            soft_side = Side(
                border_style="thin",
                color=_safe_hex_color(color_rules.get("soft_border"), "D9D9D9"),
            )
            mapped_border = Border(
                top=mapped_side, left=mapped_side, right=mapped_side, bottom=mapped_side
            )
            soft_border = Border(top=soft_side, left=soft_side, right=soft_side, bottom=soft_side)
            base_format_rules = _excel_format_rules()
            header_size = _safe_float(base_format_rules.get("header_font_size"), 10)
            data_size = _safe_float(base_format_rules.get("data_font_size"), 9)
            mapped_header_font = Font(size=header_size, bold=True)
            mapped_data_font = Font(size=data_size)
            soft_header_font = Font(size=header_size, bold=True, italic=True)
            soft_data_font = Font(size=data_size, italic=True)
            duplicate_fill = PatternFill(
                "solid", fgColor=_safe_hex_color(color_rules.get("duplicate_fill"), "FFF2CC")
            )
            wrap_alignment = Alignment(wrap_text=True, vertical="top")
            compact_alignment = Alignment(wrap_text=False, vertical="top", shrink_to_fit=True)
            checkbox_alignment = Alignment(horizontal="center", vertical="center")
            header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            def _apply_compact_internal_display(
                ws_format,
                frame_columns: list[str],
                *,
                header_row: int = 1,
            ) -> None:
                header_to_col = {name: idx + 1 for idx, name in enumerate(frame_columns)}
                comment_modes_raw = base_format_rules.get("comment_mode_by_column", {})
                comment_modes: dict[str, str] = {}
                if isinstance(comment_modes_raw, dict):
                    for raw_name, raw_mode in comment_modes_raw.items():
                        norm_name = _normalize_text(raw_name)
                        mode_text = _normalize_text(raw_mode)
                        if norm_name and mode_text in {"text", "comment", "commentalways"}:
                            if mode_text == "commentalways":
                                mode_text = "comment_always"
                            comment_modes[norm_name] = mode_text
                comment_min_length = max(
                    0, int(round(_safe_float(base_format_rules.get("comment_min_length"), 28)))
                )
                comment_author = (
                    _clean_cell_text(base_format_rules.get("comment_author", "HermesAI"))
                    or "HermesAI"
                )
                van_ban_tra_loi_norm_set = {
                    _normalize_text("Văn bản trả lời"),
                    _normalize_text("van ban tra loi"),
                }
                van_ban_tra_loi_comment_min_length = max(
                    1,
                    int(
                        round(
                            _safe_float(
                                base_format_rules.get("van_ban_tra_loi_comment_min_length"),
                                12,
                            )
                        )
                    ),
                )
                van_ban_tra_loi_font_size = _safe_float(
                    base_format_rules.get("van_ban_tra_loi_font_size"),
                    max(7.0, data_size - 1.0),
                )
                van_ban_tra_loi_comment_width = max(
                    180,
                    int(
                        round(
                            _safe_float(
                                base_format_rules.get("van_ban_tra_loi_comment_width"),
                                300,
                            )
                        )
                    ),
                )
                van_ban_tra_loi_comment_height = max(
                    90,
                    int(
                        round(
                            _safe_float(
                                base_format_rules.get("van_ban_tra_loi_comment_height"),
                                120,
                            )
                        )
                    ),
                )
                tracelog_comment_width = max(
                    220,
                    int(
                        round(
                            _safe_float(
                                base_format_rules.get("tracelog_comment_width"),
                                520,
                            )
                        )
                    ),
                )
                tracelog_comment_height = max(
                    120,
                    int(
                        round(
                            _safe_float(
                                base_format_rules.get("tracelog_comment_height"),
                                260,
                            )
                        )
                    ),
                )
                generic_comment_width = max(
                    220,
                    int(
                        round(
                            _safe_float(
                                base_format_rules.get("generic_comment_width"),
                                420,
                            )
                        )
                    ),
                )
                generic_comment_height = max(
                    120,
                    int(
                        round(
                            _safe_float(
                                base_format_rules.get("generic_comment_height"),
                                200,
                            )
                        )
                    ),
                )
                default_comment_cols = {
                    _normalize_text("tracelog"),
                    _normalize_text("lÃ½ do káº¿t thÃºc vÄƒn báº£n"),
                }

                def _comment_mode_for_column(display_col: str) -> str:
                    norm_col = _normalize_text(display_col)
                    mode = comment_modes.get(norm_col, "")
                    if norm_col in {
                        _normalize_text("tracelog"),
                        _normalize_text("ly do ket thuc van ban"),
                        _normalize_text("chuyen xu ly"),
                        _normalize_text("chuyen van ban"),
                        _normalize_text("van ban tra loi"),
                        _normalize_text("tra lai vb"),
                        _normalize_text("tra lai van ban"),
                    }:
                        if mode == "text":
                            return "text"
                        return "comment_always"
                    if mode in {"text", "comment", "comment_always"}:
                        return mode
                    if norm_col in default_comment_cols:
                        return "comment"
                    return "text"

                def _format_van_ban_tra_loi_display_text(value: object) -> str:
                    text = _clean_cell_text(value)
                    if not text:
                        return ""
                    text = text.replace("\r\n", "\n").replace("\r", "\n")
                    text = re.sub(r"\s*\n+\s*", " | ", text)
                    text = re.sub(r"\s+", " ", text).strip()
                    if "|" not in text:
                        return text
                    parts = []
                    for piece in text.split("|"):
                        normalized_piece = _clean_cell_text(piece).strip(" -")
                        if normalized_piece:
                            parts.append(normalized_piece)
                    if len(parts) <= 1:
                        return text
                    return " - ".join(parts)

                def _apply_comment_behavior(cell, display_col: str, full_text: str, *, limit: int) -> None:
                    # Never compact Excel formulas. Truncating '=HYPERLINK(...)' will
                    # corrupt workbook content and trigger Excel recovery.
                    if isinstance(full_text, str):
                        formula_text = full_text.lstrip()
                    else:
                        formula_text = str(full_text).lstrip()
                    if formula_text.startswith("=") and "HYPERLINK(" in formula_text.upper():
                        cell.value = formula_text
                        cell.comment = None
                        return

                    mode = _comment_mode_for_column(display_col)
                    norm_col = _normalize_text(display_col)
                    if norm_col in van_ban_tra_loi_norm_set:
                        full_text = _format_van_ban_tra_loi_display_text(full_text)
                    effective_comment_min_length = comment_min_length
                    if norm_col in van_ban_tra_loi_norm_set:
                        effective_comment_min_length = min(
                            effective_comment_min_length,
                            van_ban_tra_loi_comment_min_length,
                        )
                    should_compact = _should_compact_display_value(
                        full_text, min_length=max(effective_comment_min_length, 1)
                    )
                    should_comment = bool(full_text) and (
                        mode == "comment_always" or (mode == "comment" and should_compact)
                    )
                    if norm_col in van_ban_tra_loi_norm_set and bool(full_text):
                        cell.value = _format_van_ban_tra_loi_display_text(full_text)
                    elif should_compact:
                        cell.value = _build_compact_display_value(full_text, limit=limit)
                    else:
                        cell.value = _clean_cell_text(full_text)
                    if should_comment:
                        cell.comment = Comment(full_text, comment_author)
                        if norm_col in van_ban_tra_loi_norm_set:
                            comment_width = van_ban_tra_loi_comment_width
                            comment_height = van_ban_tra_loi_comment_height
                        elif norm_col == _normalize_text("tracelog"):
                            comment_width = tracelog_comment_width
                            comment_height = tracelog_comment_height
                        else:
                            comment_width = generic_comment_width
                            comment_height = generic_comment_height
                        full_len = len(full_text or "")
                        if full_len > 1200:
                            comment_height = max(comment_height, 320)
                        if full_len > 2200:
                            comment_height = max(comment_height, 420)
                            comment_width = max(comment_width, 640)
                        cell.comment.width = comment_width
                        cell.comment.height = comment_height
                    else:
                        cell.comment = None

                def _apply_van_ban_tra_loi_font(cell, display_col: str) -> None:
                    if _normalize_text(display_col) not in van_ban_tra_loi_norm_set:
                        return
                    try:
                        cell_font = copy(cell.font)
                        cell_font.sz = van_ban_tra_loi_font_size
                        cell.font = cell_font
                    except Exception:
                        pass

                def _apply_display_alignment(cell, display_col: str) -> None:
                    if _normalize_text(display_col) in van_ban_tra_loi_norm_set:
                        cell.alignment = wrap_alignment
                    else:
                        cell.alignment = compact_alignment

                portal_col_indexes = [
                    header_to_col[col_name]
                    for col_name in portal_mapped_set
                    if col_name in header_to_col
                ]
                for display_col, shadow_col in compact_display_shadows.items():
                    col_idx = header_to_col.get(display_col)
                    shadow_idx = header_to_col.get(shadow_col)
                    if not col_idx or not shadow_idx:
                        continue
                    ws_format.column_dimensions[get_column_letter(col_idx)].width = (
                        compact_width_overrides.get(display_col, 18)
                    )
                    for row_idx in range(header_row + 1, ws_format.max_row + 1):
                        cell = ws_format.cell(row_idx, col_idx)
                        shadow_cell = ws_format.cell(row_idx, shadow_idx)
                        full_value = (
                            shadow_cell.value
                            if shadow_cell.value not in (None, "")
                            else cell.value
                        )
                        full_text = "" if full_value is None else str(full_value)
                        shadow_cell.value = full_text
                        _apply_comment_behavior(
                            cell,
                            display_col,
                            full_text,
                            limit=compact_preview_limits.get(display_col, 24),
                        )
                        _apply_van_ban_tra_loi_font(cell, display_col)
                        _apply_display_alignment(cell, display_col)
                        cell.protection = openpyxl.styles.Protection(locked=False)

                for display_col in tool_generated_visible_set:
                    col_idx = header_to_col.get(display_col)
                    if not col_idx:
                        continue
                    shadow_col = compact_display_shadows.get(display_col, "")
                    shadow_idx = header_to_col.get(shadow_col) if shadow_col else None
                    for row_idx in range(header_row + 1, ws_format.max_row + 1):
                        cell = ws_format.cell(row_idx, col_idx)
                        full_value = (
                            ws_format.cell(row_idx, shadow_idx).value
                            if shadow_idx
                            and ws_format.cell(row_idx, shadow_idx).value not in (None, "")
                            else cell.value
                        )
                        if full_value in (None, ""):
                            continue
                        full_text = str(full_value)
                        _apply_comment_behavior(
                            cell,
                            display_col,
                            full_text,
                            limit=compact_preview_limits.get(display_col, 24),
                        )
                        _apply_van_ban_tra_loi_font(cell, display_col)
                        _apply_display_alignment(cell, display_col)
                        cell.protection = openpyxl.styles.Protection(locked=False)

                # Additional configured columns (including portal-mapped custom fields)
                # can also use comment mode even without shadow columns.
                for display_col in frame_columns:
                    if _comment_mode_for_column(display_col) == "text":
                        continue
                    col_idx = header_to_col.get(display_col)
                    if not col_idx:
                        continue
                    shadow_col = compact_display_shadows.get(display_col, "")
                    shadow_idx = header_to_col.get(shadow_col) if shadow_col else None
                    for row_idx in range(header_row + 1, ws_format.max_row + 1):
                        cell = ws_format.cell(row_idx, col_idx)
                        full_value = (
                            ws_format.cell(row_idx, shadow_idx).value
                            if shadow_idx
                            and ws_format.cell(row_idx, shadow_idx).value not in (None, "")
                            else cell.value
                        )
                        if full_value in (None, ""):
                            continue
                        _apply_comment_behavior(
                            cell,
                            display_col,
                            str(full_value),
                            limit=compact_preview_limits.get(display_col, 24),
                        )
                        _apply_van_ban_tra_loi_font(cell, display_col)
                        _apply_display_alignment(cell, display_col)
                        cell.protection = openpyxl.styles.Protection(locked=False)

                for row_idx in range(header_row + 1, ws_format.max_row + 1):
                    current_height = ws_format.row_dimensions[row_idx].height
                    if current_height and current_height <= 20:
                        continue
                    portal_has_long_text = False
                    for col_idx in portal_col_indexes:
                        portal_text = _clean_cell_text(ws_format.cell(row_idx, col_idx).value)
                        if len(portal_text) > 80:
                            portal_has_long_text = True
                            break
                    if not portal_has_long_text:
                        ws_format.row_dimensions[row_idx].height = 20

            def _write_daily_task_summary(ws_format, frame_df: pd.DataFrame) -> None:
                max_col = max(13, min(len(frame_df.columns), 16))
                title_fill = PatternFill(
                    "solid",
                    fgColor=_safe_hex_color(color_rules.get("summary_title_fill"), "1F4E78"),
                )
                metric_fill = PatternFill(
                    "solid",
                    fgColor=_safe_hex_color(color_rules.get("summary_metric_fill"), "D9EAF7"),
                )
                title_font = Font(
                    size=header_size,
                    bold=True,
                    color=_safe_hex_color(color_rules.get("summary_title_font"), "FFFFFF"),
                )
                metric_font = Font(
                    size=data_size,
                    bold=True,
                    color=_safe_hex_color(color_rules.get("summary_metric_font"), "1F1F1F"),
                )
                normal_font = Font(size=data_size)
                summary_border = Border(
                    top=soft_side, left=soft_side, right=soft_side, bottom=soft_side
                )
                ws_format.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
                title_cell = ws_format.cell(1, 1)
                title_cell.value = "Tá»•ng quan Daily_Tasks"
                title_cell.font = title_font
                title_cell.fill = title_fill
                title_cell.alignment = Alignment(horizontal="center", vertical="center")

                total_docs = int(len(frame_df))
                agency_rows = _top_count_rows(frame_df, "cÆ¡ quan ban hÃ nh", limit=10)
                form_rows = _top_count_rows(frame_df, "HÃ¬nh thá»©c", limit=10)
                metrics = [
                    ("Tá»•ng sá»‘ vÄƒn báº£n", total_docs),
                    ("Sá»‘ cÆ¡ quan ban hÃ nh", _unique_nonempty_count(frame_df, "cÆ¡ quan ban hÃ nh")),
                    ("Sá»‘ hÃ¬nh thá»©c", _unique_nonempty_count(frame_df, "HÃ¬nh thá»©c")),
                    ("Chi tiáº¿t", "Report task"),
                ]
                for col, (label, value) in zip((1, 4, 7, 10), metrics):
                    label_cell = ws_format.cell(2, col)
                    value_cell = ws_format.cell(2, col + 1)
                    label_cell.value = label
                    value_cell.value = value
                    label_cell.font = metric_font
                    value_cell.font = normal_font
                    label_cell.fill = metric_fill
                    value_cell.fill = metric_fill
                    label_cell.border = summary_border
                    value_cell.border = summary_border

                summary_headers = [
                    (4, 1, "CÆ¡ quan ban hÃ nh"),
                    (4, 2, "Sá»‘ vÄƒn báº£n"),
                    (4, 4, "HÃ¬nh thá»©c"),
                    (4, 5, "Sá»‘ vÄƒn báº£n"),
                ]
                for row, col, value in summary_headers:
                    cell = ws_format.cell(row, col)
                    cell.value = value
                    cell.font = metric_font
                    cell.fill = metric_fill
                    cell.border = summary_border
                    cell.alignment = header_alignment

                for offset in range(10):
                    row_idx = 5 + offset
                    if offset < len(agency_rows):
                        ws_format.cell(row_idx, 1).value = agency_rows[offset][0]
                        ws_format.cell(row_idx, 2).value = agency_rows[offset][1]
                    if offset < len(form_rows):
                        ws_format.cell(row_idx, 4).value = form_rows[offset][0]
                        ws_format.cell(row_idx, 5).value = form_rows[offset][1]
                    for col in (1, 2, 4, 5):
                        cell = ws_format.cell(row_idx, col)
                        cell.font = normal_font
                        cell.border = summary_border
                        cell.alignment = wrap_alignment

                for row_idx in range(1, _DAILY_TASK_SUMMARY_ROWS + 1):
                    ws_format.row_dimensions[row_idx].height = 20

            def _style_sheet(
                ws_format,
                frame_df: pd.DataFrame,
                header_row: int = 1,
                include_daily_summary: bool = False,
                format_snapshot: dict | None = None,
            ) -> None:
                format_rules = _excel_format_rules()
                frame_columns = list(frame_df.columns)
                visible_set = set(frame_columns)
                duplicate_highlight_set = set(_DUPLICATE_VISIBLE_FIELDS)
                hidden_set = set(hidden_cols)
                duplicate_fields_idx = (
                    frame_columns.index("_duplicate_fields") + 1
                    if "_duplicate_fields" in frame_columns
                    else None
                )
                delete_col_idx = (
                    frame_columns.index("XoÃ¡ dá»¯ liá»‡u") + 1
                    if "XoÃ¡ dá»¯ liá»‡u" in frame_columns
                    else None
                )

                if include_daily_summary:
                    _write_daily_task_summary(ws_format, frame_df)

                for cell in ws_format[header_row]:
                    col_name = str(cell.value or "")
                    is_visible = col_name in visible_set
                    is_portal_mapped = col_name in portal_mapped_set
                    if is_visible and is_portal_mapped:
                        cell.font = mapped_header_font
                        cell.border = mapped_border
                    else:
                        cell.font = soft_header_font
                        cell.border = soft_border
                    cell.alignment = header_alignment

                for row_idx, row in enumerate(
                    ws_format.iter_rows(min_row=header_row + 1), start=header_row + 1
                ):
                    duplicate_fields = set()
                    if duplicate_fields_idx:
                        raw_fields = _clean_cell_text(
                            ws_format.cell(row=row_idx, column=duplicate_fields_idx).value
                        )
                        duplicate_fields = {
                            field.strip() for field in raw_fields.split(";") if field.strip()
                        }
                    for cell in row:
                        col_name = str(ws_format.cell(row=1, column=cell.column).value or "")
                        is_visible = col_name in visible_set
                        is_portal_mapped = col_name in portal_mapped_set
                        if is_visible and is_portal_mapped:
                            cell.font = mapped_data_font
                            cell.border = mapped_border
                        else:
                            cell.font = soft_data_font
                            cell.border = soft_border
                        if col_name in duplicate_highlight_set and col_name in duplicate_fields:
                            cell.fill = duplicate_fill
                        if col_name == "háº¡n xá»­ lÃ½":
                            deadline_fill = _deadline_color_fill(cell.value)
                            if deadline_fill:
                                cell.fill = deadline_fill
                        cell.alignment = (
                            checkbox_alignment if col_name == "XoÃ¡ dá»¯ liá»‡u" else wrap_alignment
                        )
                        cell.protection = openpyxl.styles.Protection(locked=False)

                _apply_compact_internal_display(
                    ws_format,
                    frame_columns,
                    header_row=header_row,
                )
                ws_format.protection.sheet = False
                ws_format.protection.password = ""
                if frame_columns and ws_format.max_row > header_row:
                    ws_format.auto_filter.ref = (
                        f"A{header_row}:{get_column_letter(len(frame_columns))}{ws_format.max_row}"
                    )
                    ws_format.freeze_panes = f"A{header_row + 1}"
                if delete_col_idx and ws_format.max_row > header_row:
                    try:
                        dv = DataValidation(
                            type="list",
                            formula1='"XOA,KHONG"',
                            allow_blank=True,
                            showErrorMessage=True,
                            showInputMessage=True,
                        )
                        dv.promptTitle = "XoÃ¡ dá»¯ liá»‡u"
                        dv.prompt = "Nháº­p/chá»n XOA Ä‘á»ƒ xoÃ¡ file download tháº­t khi cháº¡y láº¡i; Ä‘á»ƒ trá»‘ng hoáº·c KHONG Ä‘á»ƒ giá»¯ nguyÃªn."
                        dv.errorTitle = "GiÃ¡ trá»‹ khÃ´ng há»£p lá»‡"
                        dv.error = "Chá»‰ dÃ¹ng XOA, KHONG hoáº·c Ä‘á»ƒ trá»‘ng."
                        ws_format.add_data_validation(dv)
                        delete_letter = get_column_letter(delete_col_idx)
                        dv.add(
                            f"{delete_letter}{header_row + 1}:{delete_letter}{max(ws_format.max_row + 500, header_row + 1000)}"
                        )
                    except Exception as exc:
                        logger.debug("[ExcelFormat] Skip delete data validation: %s", exc)

                for col_idx, col_name in enumerate(frame_columns, 1):
                    col_letter = get_column_letter(col_idx)
                    norm_col_name = _normalize_text(col_name)
                    max_length = len(str(col_name))
                    for row_cells in ws_format.iter_rows(
                        min_col=col_idx, max_col=col_idx, min_row=header_row + 1
                    ):
                        for cell in row_cells:
                            try:
                                if cell.value:
                                    lines = str(cell.value).split("\n")
                                    for line in lines:
                                        if len(line) > max_length:
                                            max_length = len(line)
                            except Exception:
                                pass
                    optimal_width = min(max_length + 2, 50)
                    if str(col_name) == "háº¡n xá»­ lÃ½":
                        optimal_width = min(max_length + 8, 50)
                    if str(col_name) == "XoÃ¡ dá»¯ liá»‡u":
                        optimal_width = 12
                    if str(col_name) == processed_marker_col:
                        optimal_width = min(max_length + 8, 36)
                    if str(col_name) == "STT" and format_rules.get("stt_auto_fit_tight", True):
                        max_stt_len = max(len(str(ws_format.max_row - header_row)), 3)
                        min_stt = int(_safe_float(format_rules.get("stt_min_width"), 4))
                        max_stt = int(_safe_float(format_rules.get("stt_max_width"), 7))
                        optimal_width = min(max(max_stt_len + 1, min_stt), max_stt)
                    if str(col_name) == "tracelog":
                        optimal_width = _safe_float(format_rules.get("tracelog_column_width"), 50)
                    if str(col_name) == "file download":
                        optimal_width = _safe_float(format_rules.get("download_column_width"), 26)
                    if norm_col_name in {
                        _normalize_text("Văn bản trả lời"),
                        _normalize_text("van ban tra loi"),
                    }:
                        optimal_width = _safe_float(
                            format_rules.get("van_ban_tra_loi_column_width"),
                            20,
                        )
                    ws_format.column_dimensions[col_letter].width = optimal_width

                _apply_excel_readability_defaults(
                    ws_format,
                    header_rows={header_row},
                    format_rules=format_rules,
                )
                _restore_user_excel_format(ws_format, frame_df, format_snapshot or {}, header_row)
                _apply_legacy_excel_widths(
                    ws_format,
                    frame_columns,
                    format_snapshot or {},
                )
                _apply_excel_row_autofit(
                    ws_format,
                    header_row=header_row,
                    format_rules=format_rules,
                )

                for col_idx, col_name in enumerate(frame_columns, 1):
                    col_letter = get_column_letter(col_idx)
                    norm_col_name = _normalize_text(col_name)
                    if str(col_name) == "STT" and format_rules.get("stt_auto_fit_tight", True):
                        max_stt_len = max(len(str(ws_format.max_row - header_row)), 3)
                        min_stt = int(_safe_float(format_rules.get("stt_min_width"), 4))
                        max_stt = int(_safe_float(format_rules.get("stt_max_width"), 7))
                        ws_format.column_dimensions[col_letter].width = min(
                            max(max_stt_len + 1, min_stt),
                            max_stt,
                        )
                    elif str(col_name) == "tracelog":
                        ws_format.column_dimensions[col_letter].width = _safe_float(
                            format_rules.get("tracelog_column_width"),
                            50,
                        )
                    elif str(col_name) == "file download":
                        ws_format.column_dimensions[col_letter].width = _safe_float(
                            format_rules.get("download_column_width"),
                            26,
                        )
                    elif norm_col_name in {
                        _normalize_text("Văn bản trả lời"),
                        _normalize_text("van ban tra loi"),
                    }:
                        ws_format.column_dimensions[col_letter].width = _safe_float(
                            format_rules.get("van_ban_tra_loi_column_width"),
                            20,
                        )
                    elif str(col_name) in compact_width_overrides:
                        ws_format.column_dimensions[col_letter].width = compact_width_overrides[
                            str(col_name)
                        ]
                legacy_widths_changed = _apply_legacy_excel_widths(
                    ws_format,
                    frame_columns,
                    format_snapshot or {},
                )
                if frame_columns and ws_format.max_row > header_row:
                    ws_format.auto_filter.ref = (
                        f"A{header_row}:{get_column_letter(len(frame_columns))}{ws_format.max_row}"
                    )
                    ws_format.freeze_panes = f"A{header_row + 1}"
                if legacy_widths_changed:
                    _apply_excel_row_autofit(
                        ws_format,
                        header_row=header_row,
                        format_rules=format_rules,
                    )

                deadline_col_idx = (
                    frame_columns.index("háº¡n xá»­ lÃ½") + 1
                    if "háº¡n xá»­ lÃ½" in frame_columns
                    else None
                )
                duplicate_fields_idx = (
                    frame_columns.index("_duplicate_fields") + 1
                    if "_duplicate_fields" in frame_columns
                    else None
                )
                if deadline_col_idx:
                    for row_idx in range(header_row + 1, ws_format.max_row + 1):
                        cell = ws_format.cell(row_idx, deadline_col_idx)
                        deadline_fill = _deadline_color_fill(cell.value)
                        if deadline_fill and _is_default_excel_fill(cell):
                            cell.fill = deadline_fill
                if duplicate_fields_idx:
                    duplicate_col_indexes = {
                        col_name: frame_columns.index(col_name) + 1
                        for col_name in _DUPLICATE_VISIBLE_FIELDS
                        if col_name in frame_columns
                    }
                    for row_idx in range(header_row + 1, ws_format.max_row + 1):
                        raw_fields = _clean_cell_text(
                            ws_format.cell(row_idx, duplicate_fields_idx).value
                        )
                        duplicate_fields = {
                            field.strip() for field in raw_fields.split(";") if field.strip()
                        }
                        for field_name in duplicate_fields:
                            col_idx = duplicate_col_indexes.get(field_name)
                            if col_idx:
                                cell = ws_format.cell(row_idx, col_idx)
                                if _is_default_excel_fill(cell):
                                    cell.fill = duplicate_fill

                for hidden_name in hidden_set:
                    if hidden_name in frame_columns:
                        hidden_idx = frame_columns.index(hidden_name) + 1
                        ws_format.column_dimensions[get_column_letter(hidden_idx)].hidden = True

                ws_format.protection.sheet = False
                ws_format.protection.formatColumns = False
                ws_format.protection.formatRows = False
                ws_format.protection.formatCells = False

            if "Daily_Tasks" in wb_format.sheetnames:
                _style_sheet(
                    wb_format["Daily_Tasks"],
                    df_combined,
                    header_row=daily_header_row,
                    include_daily_summary=False,
                    format_snapshot=daily_format_snapshot,
                )
            if processed_sheet_name in wb_format.sheetnames:
                _style_sheet(
                    wb_format[processed_sheet_name],
                    df_processed,
                    format_snapshot=processed_format_snapshot,
                )

            preferred_order = [
                name
                for name in ["Daily_Tasks", processed_sheet_name]
                if name in wb_format.sheetnames
            ]
            for ws in wb_format.worksheets:
                if ws.title not in preferred_order:
                    preferred_order.append(ws.title)
            wb_format._sheets = [wb_format[name] for name in preferred_order]
            wb_format.save(file_path)
            logger.info("[ExcelExport] formatting saved path=%s", file_path)
            base_name, _ = os.path.splitext(filename)
            main_source_guide_path = os.path.join(
                output_dir, f"{base_name}_source_structure_guide.txt"
            )
            _write_source_structure_guide(
                main_source_guide_path,
                main_excel_path=file_path,
            )
            try:
                logger.info("[ExcelExport] report export start path=%s", file_path)
                (
                    report_file_path,
                    guide_file_path,
                    report_source_guide_path,
                    global_template_path,
                    customization_guide_path,
                    infographic_json_path,
                    presentation_outline_path,
                    infographic_svg_path,
                ) = _export_separate_report_task_file(
                    output_dir=output_dir,
                    filename=filename,
                    df_active=df_combined,
                    df_processed=df_processed,
                )
                notify_user(f"Da tao file report rieng: {report_file_path}", "INFO")
                notify_user(f"Guide config report: {guide_file_path}", "INFO")
                notify_user(f"Guide cau truc nguon report: {report_source_guide_path}", "INFO")
                notify_user(f"Template chuan Basel+WorldBank: {global_template_path}", "INFO")
                notify_user(f"Guide tuy chinh report: {customization_guide_path}", "INFO")
                notify_user(f"Infographic JSON: {infographic_json_path}", "INFO")
                notify_user(f"Presentation outline: {presentation_outline_path}", "INFO")
                notify_user(f"Infographic SVG: {infographic_svg_path}", "INFO")
                notify_user(f"Guide cau truc nguon main: {main_source_guide_path}", "INFO")
                logger.info("[ExcelExport] report export done path=%s", file_path)
            except Exception as report_exc:
                logger.warning(
                    "[ReportTask] Failed to export separate report file: %s", report_exc
                )
        except Exception as e:
            logger.exception("[ExcelExport] post-processing failed path=%s", file_path)
            logger.warning(f"Lá»—i háº­u xá»­ lÃ½ Ä‘á»‹nh dáº¡ng Excel: {e}")

        notify_user(f"Xuáº¥t file Excel thÃ nh cÃ´ng: {file_path}", "SUCCESS")
        logger.info("[ExcelExport] complete path=%s rows=%s", file_path, len(df_combined))
        return df_combined

        df_combined = df_new

        file_exists = os.path.exists(file_path)
        if append_existing and file_exists:
            try:
                df_old = read_excel_sheet_with_header_scan(file_path, sheet_name="Daily_Tasks")
                df_old = df_old.rename(columns=legacy_renames)
                if (
                    "deadline_days_display" in df_old.columns
                    and "Sá»‘ ngÃ y xá»­ lÃ½" not in df_old.columns
                ):
                    df_old["Sá»‘ ngÃ y xá»­ lÃ½"] = df_old["deadline_days_display"]
                df_combined = pd.concat([df_old, df_new], ignore_index=True)
                notify_user(f"Ã„ÂÃƒÂ£ nÃ¡ÂºÂ¡p file Master cÃ…Â©: {len(df_old)} dÃƒÂ²ng", "INFO")
            except Exception as e:
                notify_user(
                    f"KhÃƒÂ´ng thÃ¡Â»Æ’ Ã„â€˜Ã¡Â»Âc file Master cÃ…Â© (sÃ¡ÂºÂ½ ghi Ã„â€˜ÃƒÂ¨ file mÃ¡Â»â€ºi): {e}",
                    "WARNING",
                )
                if "not a zip file" in str(e).lower():
                    _quarantine_corrupt_excel_file("badzip_on_read_master")

        check_cols = []
        for c in _DUPLICATE_VISIBLE_FIELDS:
            if c in df_combined.columns:
                check_cols.append(c)

        if append_existing and check_cols:
            if "df_old" in locals() and not df_old.empty:
                df_combined = pd.concat([df_old, df_new], ignore_index=True)
            else:
                df_combined = df_new

            df_check = df_combined[check_cols].copy()
            for c in check_cols:
                df_check[c] = (
                    df_check[c]
                    .astype(str)
                    .str.replace(r"\.0$", "", regex=True)
                    .str.strip()
                    .str.lower()
                )
                df_check[c] = df_check[c].replace(["nan", "none", ""], pd.NA)

            unique_indices = df_check.drop_duplicates(keep="first").index
            df_combined = df_combined.loc[unique_indices]

        preserved_extra_columns = [
            c for c in df_combined.columns if c not in output_columns and c != "delete_data"
        ]
        if preserved_extra_columns:
            output_columns.extend(preserved_extra_columns)

        df_combined = df_combined.reindex(columns=output_columns, fill_value="")
        if "XoÃ¡ dá»¯ liá»‡u" in df_combined.columns:
            df_combined["XoÃ¡ dá»¯ liá»‡u"] = df_combined["XoÃ¡ dá»¯ liá»‡u"].map(normalize_checkbox_display)
        df_combined = _repair_download_columns_from_manifests(df_combined, file_path)
        dup_source_cols = list(_DUPLICATE_VISIBLE_FIELDS)
        dup_counts: dict[str, dict[str, int]] = {}
        for c in dup_source_cols:
            if c in df_combined.columns:
                dup_counts[c] = (
                    df_combined[c]
                    .fillna("")
                    .map(_normalize_text)
                    .value_counts(dropna=False)
                    .to_dict()
                )
            else:
                dup_counts[c] = {}

        exact_counts = (
            df_combined["_duplicate_exact_key"].fillna("").value_counts(dropna=False).to_dict()
            if "_duplicate_exact_key" in df_combined.columns
            else {}
        )

        duplicate_fields = []
        duplicate_clusters = []
        duplicate_any = []
        for _, row in df_combined.iterrows():
            row_dict = row.to_dict()
            fields = []
            for c in dup_source_cols:
                norm_value = _normalize_text(row_dict.get(c, ""))
                if norm_value and dup_counts.get(c, {}).get(norm_value, 0) > 1:
                    fields.append(c)
            exact_key = row_dict.get("_duplicate_exact_key", "")
            exact_dup = exact_counts.get(exact_key, 0) > 1 if exact_key else False
            duplicate_any.append(bool(fields or exact_dup))
            duplicate_fields.append("; ".join(fields))
            cluster = ""
            for c in dup_source_cols:
                norm_value = _normalize_text(row_dict.get(c, ""))
                if norm_value and dup_counts.get(c, {}).get(norm_value, 0) > 1:
                    cluster = norm_value
                    break
            duplicate_clusters.append(cluster or exact_key)

        df_combined["_duplicate_fields"] = duplicate_fields
        df_combined["_duplicate_cluster_key"] = duplicate_clusters
        df_combined["_duplicate_any"] = duplicate_any

        sort_cols = [
            c
            for c in [
                "_sort_priority",
                "_sort_deadline_days",
                "_sort_agency",
                "_duplicate_cluster_key",
                "_duplicate_exact_key",
                "Record ID",
            ]
            if c in df_combined.columns
        ]
        if sort_cols:
            df_combined = df_combined.sort_values(by=sort_cols, kind="stable")

        df_combined = df_combined.reset_index(drop=True)
        if "STT" in df_combined.columns:
            df_combined["STT"] = range(
                1, len(df_combined) + 1
            )  # 3. Ghi file an toÃ n (Atomic Write - Standard 7)
        # Sá»­ dá»¥ng pd.ExcelWriter Ä‘á»ƒ trÃ¡nh lá»—i vÃ  khÃ´ng chÃ¨n Ä‘á»‹nh dáº¡ng phá»©c táº¡p
        with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
            df_combined.to_excel(writer, sheet_name="Daily_Tasks", index=False)

        # 3.1. Háº­u xá»­ lÃ½ (Post-processing) - Canh lá», Wrap text, Border
        try:
            wb_format = openpyxl.load_workbook(file_path)
            if "Daily_Tasks" in wb_format.sheetnames:
                ws_format = wb_format["Daily_Tasks"]

                from openpyxl.styles import Font, Alignment, Border, Side
                from openpyxl.utils import get_column_letter

                color_rules = _excel_color_rules()
                format_rules = _excel_format_rules()
                header_size = _safe_float(format_rules.get("header_font_size"), 10)
                data_size = _safe_float(format_rules.get("data_font_size"), 9)
                mapped_side = Side(
                    border_style="medium",
                    color=_safe_hex_color(color_rules.get("mapped_border"), "000000"),
                )
                soft_side = Side(
                    border_style="thin",
                    color=_safe_hex_color(color_rules.get("soft_border"), "D9D9D9"),
                )
                mapped_border = Border(
                    top=mapped_side, left=mapped_side, right=mapped_side, bottom=mapped_side
                )
                soft_border = Border(
                    top=soft_side, left=soft_side, right=soft_side, bottom=soft_side
                )
                mapped_header_font = Font(size=header_size, bold=True)
                mapped_data_font = Font(size=data_size)
                soft_header_font = Font(size=header_size, bold=True, italic=True)
                soft_data_font = Font(size=data_size, italic=True)
                wrap_alignment = Alignment(wrap_text=True, vertical="top")
                checkbox_alignment = Alignment(horizontal="center", vertical="center")
                header_alignment = Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                )
                visible_set = set(visible_columns)
                portal_mapped_set = {
                    "Sá»‘ Ä‘áº¿n",
                    "HÃ¬nh thá»©c",
                    "kÃ½ hiá»‡u",
                    "trÃ­ch yáº¿u",
                    "cÆ¡ quan ban hÃ nh",
                    "ngÃ y Ä‘áº¿n",
                    "háº¡n xá»­ lÃ½",
                    "lÃ½ do káº¿t thÃºc vÄƒn báº£n",
                    "Tráº£ láº¡i VB",
                    "Chuyá»ƒn xá»­ lÃ½",
                    "VÄƒn báº£n tráº£ lá»i",
                }

                for cell in ws_format[1]:
                    col_name = str(cell.value or "")
                    is_visible = col_name in visible_set
                    is_portal_mapped = col_name in portal_mapped_set
                    if is_visible and is_portal_mapped:
                        cell.font = mapped_header_font
                        cell.border = mapped_border
                    else:
                        cell.font = soft_header_font
                        cell.border = soft_border
                    cell.alignment = header_alignment

                for row in ws_format.iter_rows(min_row=2):
                    for cell in row:
                        col_name = str(ws_format.cell(row=1, column=cell.column).value or "")
                        is_visible = col_name in visible_set
                        is_portal_mapped = col_name in portal_mapped_set
                        if is_visible and is_portal_mapped:
                            cell.font = mapped_data_font
                            cell.border = mapped_border
                        else:
                            cell.font = soft_data_font
                            cell.border = soft_border
                        cell.alignment = (
                            checkbox_alignment if col_name == "XoÃ¡ dá»¯ liá»‡u" else wrap_alignment
                        )
                        cell.protection = openpyxl.styles.Protection(locked=False)

                ws_format.protection.sheet = False
                ws_format.protection.password = ""

                for col_idx, col_name in enumerate(df_combined.columns, 1):
                    col_letter = get_column_letter(col_idx)
                    max_length = len(str(col_name))
                    for row_cells in ws_format.iter_rows(
                        min_col=col_idx, max_col=col_idx, min_row=2
                    ):
                        for cell in row_cells:
                            try:
                                if cell.value:
                                    lines = str(cell.value).split("\n")
                                    for line in lines:
                                        if len(line) > max_length:
                                            max_length = len(line)
                            except Exception:
                                pass
                    optimal_width = min(max_length + 2, 50)
                    if str(col_name) == "háº¡n xá»­ lÃ½":
                        optimal_width = min(max_length + 8, 50)
                    if str(col_name) == "XoÃ¡ dá»¯ liá»‡u":
                        optimal_width = 12
                    ws_format.column_dimensions[col_letter].width = optimal_width

                for hidden_name in [
                    "deadline_days_display",
                    "ngay_van_ban_col",
                    "status",
                    "tridrecord",
                    "flyid",
                    "Bot_Metadata",
                ]:
                    if hidden_name in df_combined.columns:
                        hidden_idx = df_combined.columns.get_loc(hidden_name) + 1
                        ws_format.column_dimensions[get_column_letter(hidden_idx)].hidden = True

                ws_format.protection.sheet = False
                ws_format.protection.formatColumns = False
                ws_format.protection.formatRows = False
                ws_format.protection.formatCells = False
                wb_format.save(file_path)
        except Exception as e:
            logger.exception("[ExcelExport] post-processing failed path=%s", file_path)
            logger.warning(f"Lá»—i háº­u xá»­ lÃ½ Ä‘á»‹nh dáº¡ng Excel: {e}")

        notify_user(f"Xuáº¥t file Excel thÃ nh cÃ´ng: {file_path}", "SUCCESS")

        return df_combined

    # 4. Xá»­ lÃ½ biá»‡t lá»‡ (Error Handling)
    except PermissionError:
        logger.exception("PermissionError while exporting Excel")
        notify_user(
            "[STC Notify] File Excel Ä‘ang má»Ÿ, khÃ´ng thá»ƒ ghi dá»¯ liá»‡u. Vui lÃ²ng Ä‘Ã³ng file.", "ERROR"
        )
    except Exception as e:
        logger.exception(f"Lá»—i xuáº¥t Excel: {e}")
        notify_user(f"Lá»—i xuáº¥t Excel: {e}", "ERROR")


def load_config() -> dict:
    import json

    config_path = resolve_config_path()
    if not config_path.exists():
        candidates = "\n".join(f" - {path}" for path in _candidate_config_paths())
        raise FileNotFoundError(f"[ERROR] Configuration file not found. Checked:\n{candidates}")
    with open(config_path, "r", encoding="utf-8-sig") as f:
        base_config = json.load(f)
    merged = base_config if isinstance(base_config, dict) else {}
    for secret_path in _config_secret_paths():
        if not secret_path.exists():
            continue
        with open(secret_path, "r", encoding="utf-8-sig") as f:
            secret_config = json.load(f)
        if isinstance(secret_config, dict):
            merged = _deep_merge_dict(merged, secret_config)
    return merged


def _repair_notify_text(text: str) -> str:
    raw = str(text or "")
    if not raw:
        return ""
    normalized = raw.replace("\r\n", "\n").replace("\r", "\n")
    repaired_lines: list[str] = []
    for line in normalized.split("\n"):
        repaired_lines.append(lean_raw_value(line))
    repaired = "\n".join(repaired_lines)
    repaired = re.sub(r"[ \t]*\n[ \t]*", "\n", repaired).strip()
    return repaired or lean_raw_value(raw)


def _status_notify_enabled() -> bool:
    """Gate all desktop toast UI.

    Production/detached runs must be log-only by default. Even overrideredirect
    Tk windows can briefly activate on some Windows setups and steal focus from
    the user's current app/game.
    """
    import sys

    value = os.environ.get("STC_STATUS_NOTIFY")
    if value is None:
        return False
    value = str(value or "").strip().lower()
    if value in {"1", "true", "on", "yes", "enable", "enabled"}:
        return "--detached" not in sys.argv or os.environ.get("STC_ALLOW_DETACHED_TOASTS") == "1"
    return False


def _classify_status_toast(message: str, level: str) -> str:
    text = _repair_notify_text(message).lower()
    if level == "ERROR":
        return "error"
    if any(token in text for token in ("retry", "thu lai", "đợi", "doi", "wait", "quarantine")):
        return "retry"
    if level == "WARNING":
        return "retry"
    if any(
        token in text
        for token in (
            "đăng nhập thành công",
            "dang nhap thanh cong",
            "đã quét hết",
            "da quet het",
            "xuất file excel thành công",
            "xuat file excel thanh cong",
            "đã xuất file dữ liệu mới",
            "da xuat file du lieu moi",
            "hoàn tất",
            "hoan tat",
            "task completed",
        )
    ):
        return "success"
    return "running"


def _extract_progress_page(message: str) -> int | None:
    text = _repair_notify_text(message).lower()
    match = re.search(r"\btrang\s+(\d+)\b", text)
    if match:
        try:
            return int(match.group(1))
        except Exception:
            return None
    return None


def _extract_progress_counts(message: str) -> tuple[int | None, int | None]:
    text = _repair_notify_text(message)
    if not text:
        return None, None
    patterns = (
        r"\[(\d+)\s*/\s*(\d+)\]",
        r"\b(\d+)\s*/\s*(\d+)\b",
    )
    for pattern in patterns:
        match = re.search(pattern, text)
        if not match:
            continue
        try:
            current = int(match.group(1))
            total = int(match.group(2))
        except Exception:
            continue
        if total > 0 and current >= 0:
            return current, total
    return None, None


def _infer_status_stage(message: str) -> str:
    text = _repair_notify_text(message).strip()
    lower = text.lower()
    stage_rules = (
        (("tai file", "download", "quarantine"), "Tai file / Download"),
        (("cao du lieu", "quet", "trang", "scrape"), "Quet du lieu / Scrape"),
        (("dang nhap", "login"), "Dang nhap / Login"),
        (("report", "bao cao"), "Bao cao / Report"),
        (("xuat file", "excel", "export"), "Xuat file / Export"),
        (("retry", "thu lai", "doi", "wait"), "Thu lai / Retry"),
        (("stop all", "hard stop", "crash", "loi", "error"), "Canh bao / Alert"),
    )
    for tokens, label in stage_rules:
        if any(token in lower for token in tokens):
            return label
    return "Tac vu / Task"


def _build_status_context(message: str, level: str, context: dict | None = None) -> dict:
    import builtins
    import time

    ctx: dict = {}
    snapshot = getattr(builtins, "_stc_status_context", {})
    if isinstance(snapshot, dict):
        updated_at = float(snapshot.get("updated_at", 0.0) or 0.0)
        if updated_at and time.time() - updated_at <= 30:
            ctx.update(snapshot)
    if isinstance(context, dict):
        ctx.update({k: v for k, v in context.items() if v not in (None, "")})

    safe_message = _repair_notify_text(message).strip()
    current, total = _extract_progress_counts(safe_message)
    if current is not None:
        ctx["current"] = current
    if total is not None:
        ctx["total"] = total
    low_message = safe_message.lower()
    if safe_message.startswith("OK:"):
        ctx["last_result"] = "Download OK"
        ctx["last_output"] = safe_message[3:].strip()
    elif safe_message.startswith("REUSED:"):
        ctx["last_result"] = "Reused existing file"
        ctx["last_output"] = safe_message[7:].strip()
    elif safe_message.startswith("RESTORED:"):
        ctx["last_result"] = "Restored from quarantine"
        ctx["last_output"] = safe_message[9:].strip()
    elif safe_message.startswith("QUARANTINE:"):
        ctx["last_result"] = "Quarantine"
        ctx["last_output"] = safe_message[11:].strip()
        ctx["last_issue"] = safe_message
    elif "xuất file excel thành công:" in low_message or "xuat file excel thanh cong:" in low_message:
        path_text = safe_message.split(":", 1)[1].strip() if ":" in safe_message else safe_message
        ctx["last_result"] = "Excel saved"
        ctx["last_output"] = path_text
        ctx["excel_path"] = path_text
    elif level.upper() in {"ERROR", "WARNING"}:
        ctx["last_issue"] = safe_message
    ctx["summary"] = safe_message[:240]
    ctx["detail"] = _repair_notify_text(str(ctx.get("detail") or safe_message)).strip()[:700]
    ctx["stage"] = _repair_notify_text(str(ctx.get("stage") or _infer_status_stage(safe_message))).strip()[:80]
    ctx["level"] = str(level or ctx.get("level") or "INFO").upper()
    return ctx


def _status_snapshot_path() -> Path:
    raw_path = str(os.environ.get("STC_STATUS_SNAPSHOT", "") or "").strip()
    if raw_path:
        return Path(raw_path)
    return _LOG_DIR / "task_progress_state.json"


def _write_status_snapshot(context: dict) -> None:
    import time

    if not isinstance(context, dict):
        return
    try:
        snapshot_path = _status_snapshot_path()
        snapshot_path.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "pid": os.getpid(),
            "stage": _repair_notify_text(str(context.get("stage", "") or "")).strip()[:80],
            "summary": _repair_notify_text(str(context.get("summary", "") or "")).strip()[:240],
            "detail": _repair_notify_text(str(context.get("detail", "") or "")).strip()[:700],
            "level": str(context.get("level", "INFO") or "INFO").upper(),
            "current": int(context.get("current")) if isinstance(context.get("current"), int) else None,
            "total": int(context.get("total")) if isinstance(context.get("total"), int) else None,
            "updated_at": float(context.get("updated_at", time.time()) or time.time()),
            "updated_iso": datetime.now().isoformat(timespec="seconds"),
        }
        text_keys = (
            "portal_total_text",
            "page_total_text",
            "eta_text",
            "ping_text",
            "download_wait_text",
            "download_signal",
            "record_id",
            "symbol",
            "agency",
            "last_result",
            "last_output",
            "last_issue",
            "excel_path",
        )
        int_keys = (
            "portal_current",
            "page_current",
            "keep_count",
            "skip_count",
            "ok_count",
            "error_count",
            "download_handled_count",
        )
        for key in text_keys:
            raw = context.get(key)
            if raw not in (None, ""):
                payload[key] = _repair_notify_text(str(raw)).strip()[:80]
        for key in int_keys:
            raw = context.get(key)
            if isinstance(raw, (int, float)):
                payload[key] = int(raw)
        tmp_path = snapshot_path.with_suffix(snapshot_path.suffix + ".tmp")
        tmp_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        tmp_path.replace(snapshot_path)
    except Exception:
        pass


def update_status_context(
    *,
    stage: str | None = None,
    current: int | None = None,
    total: int | None = None,
    summary: str | None = None,
    detail: str | None = None,
    level: str = "INFO",
    emit: bool = False,
    extras: dict | None = None,
) -> dict:
    import builtins
    import time

    ctx = getattr(builtins, "_stc_status_context", {})
    if not isinstance(ctx, dict):
        ctx = {}
    if stage not in (None, ""):
        ctx["stage"] = _repair_notify_text(str(stage)).strip()[:80]
    if isinstance(current, (int, float)) and current >= 0:
        ctx["current"] = int(current)
    if isinstance(total, (int, float)) and total > 0:
        ctx["total"] = int(total)
    if summary not in (None, ""):
        ctx["summary"] = _repair_notify_text(str(summary)).strip()[:240]
    if detail not in (None, ""):
        ctx["detail"] = _repair_notify_text(str(detail)).strip()[:700]
    if isinstance(extras, dict):
        for key, value in extras.items():
            if not isinstance(key, str) or not key:
                continue
            ctx[key] = value
    ctx["level"] = str(level or ctx.get("level") or "INFO").upper()
    ctx["updated_at"] = time.time()
    setattr(builtins, "_stc_status_context", ctx)
    _write_status_snapshot(ctx)

    if emit:
        curr = ctx.get("current")
        ttl = ctx.get("total")
        if isinstance(curr, int) and isinstance(ttl, int) and ttl > 0:
            interval = 1 if ttl <= 12 else 5 if ttl <= 100 else 10
            should_emit = curr in {0, 1, ttl} or curr % interval == 0
            if should_emit:
                bucket = curr if curr in {0, 1, ttl} else (curr // interval) * interval
                emit_key = f"{ctx.get('stage', '')}|{bucket}/{ttl}|{ctx.get('level', 'INFO')}"
                last_key = getattr(builtins, "_stc_status_progress_emit_key", "")
                if emit_key != last_key:
                    setattr(builtins, "_stc_status_progress_emit_key", emit_key)
                    _emit_status_toast(ctx.get("summary") or ctx.get("detail") or ctx.get("stage") or "", level=ctx["level"], context=ctx)
    return ctx


def _should_emit_status_toast(message: str, level: str) -> bool:
    text = _repair_notify_text(message).lower()
    if not text:
        return False
    noisy_tokens = (
        "đang quét danh sách tài liệu từ bảng dữ liệu",
        "dang quet danh sach",
        "đang chờ dữ liệu tải vào bảng",
        "dang cho du lieu",
        "adaptive wait",
        "guide config report:",
        "guide cau truc nguon",
        "template chuan basel+worldbank",
        "infographic json:",
        "presentation outline:",
        "infographic svg:",
        "paths]",
        "[paths]",
    )
    if any(token in text for token in noisy_tokens):
        return False
    progress_current, progress_total = _extract_progress_counts(text)
    if progress_current is not None and progress_total:
        interval = 1 if progress_total <= 12 else 5 if progress_total <= 100 else 10
        return (
            progress_current in {0, 1, progress_total}
            or progress_current % interval == 0
            or level in {"ERROR", "WARNING", "SUCCESS"}
        )
    page_num = _extract_progress_page(text)
    if page_num is not None:
        return page_num <= 1 or page_num % 5 == 0
    if "đã tìm thấy" in text or "da tim thay" in text:
        return False
    important_tokens = (
        "khởi động",
        "khoi dong",
        "đăng nhập",
        "dang nhap",
        "portal shell ready",
        "mở menu",
        "mo menu",
        "quét hết",
        "quet het",
        "retry",
        "thử lại",
        "thu lai",
        "quarantine",
        "stop all",
        "hard stop",
        "crash",
        "lỗi",
        "loi",
        "xuất file",
        "xuat file",
        "report export",
        "task completed",
        "hoàn tất",
        "hoan tat",
        "đang quét trang",
        "dang quet trang",
    )
    return level in {"ERROR", "WARNING", "SUCCESS"} or any(token in text for token in important_tokens)


def _emit_status_toast(message: str, level: str = "INFO", context: dict | None = None) -> None:
    import builtins
    import subprocess
    import sys
    import time

    if not _status_notify_enabled():
        return
    safe_message = _repair_notify_text(message).strip()
    if not safe_message or not _should_emit_status_toast(safe_message, level):
        return

    ctx = _build_status_context(safe_message, level, context=context)
    toast_kind = _classify_status_toast(safe_message, level)
    dedupe_key = (
        f"{toast_kind}|"
        f"{re.sub(r'\\s+', ' ', safe_message).strip().lower()}|"
        f"{ctx.get('stage', '').lower()}|"
        f"{ctx.get('current')}|{ctx.get('total')}"
    )
    recent_map = getattr(builtins, "_stc_status_toast_recent", {})
    if not isinstance(recent_map, dict):
        recent_map = {}
    now_ts = time.time()
    recent_map = {
        key: ts for key, ts in recent_map.items() if isinstance(ts, (int, float)) and now_ts - ts <= 45
    }
    last_ts = recent_map.get(dedupe_key)
    if isinstance(last_ts, (int, float)) and now_ts - last_ts < 8:
        setattr(builtins, "_stc_status_toast_recent", recent_map)
        return
    recent_map[dedupe_key] = now_ts
    setattr(builtins, "_stc_status_toast_recent", recent_map)

    palette = {
        "success": {"accent": "#17803D", "badge": "GREEN", "title": "Success"},
        "error": {"accent": "#C62828", "badge": "RED", "title": "Error"},
        "retry": {"accent": "#D68910", "badge": "YELLOW", "title": "Retry"},
        "running": {"accent": "#1565C0", "badge": "BLUE", "title": "Running"},
    }.get(toast_kind, {"accent": "#1565C0", "badge": "BLUE", "title": "Running"})

    duration_s = 10
    title = f"STC Bot | {palette['title']}"
    current = ctx.get("current")
    total = ctx.get("total")
    progress_text = ""
    if isinstance(current, int) and isinstance(total, int) and total > 0:
        percent = max(0.0, min(100.0, (current / total) * 100.0))
        progress_text = f"Running {current}/{total} ({percent:.1f}%) | Dang chay {current}/{total}"
    stage_text = str(ctx.get("stage") or "Tac vu / Task")
    summary_text = str(ctx.get("summary") or safe_message)[:240]
    detail_text = str(ctx.get("detail") or safe_message)[:700]
    message_js = json.dumps(summary_text, ensure_ascii=False)
    detail_js = json.dumps(detail_text, ensure_ascii=False)
    stage_js = json.dumps(stage_text, ensure_ascii=False)
    progress_js = json.dumps(progress_text, ensure_ascii=False)
    hint_js = json.dumps("Hover/click for detail | Re chuot/click de xem", ensure_ascii=False)
    title_js = json.dumps(title, ensure_ascii=False)
    accent_js = json.dumps(palette["accent"])
    badge_js = json.dumps(palette["badge"])
    duration_js = int(duration_s)
    code = f"""import tkinter as tk
import tkinter.font as tkfont
try:
    root = tk.Tk()
except Exception:
    raise SystemExit(0)
root.overrideredirect(True)
root.geometry("338x112+0+0")
root.configure(bg="white")
root.attributes("-topmost", False)
root.attributes("-alpha", 0.98)
def _place():
    try:
        sw = root.winfo_screenwidth()
        sh = root.winfo_screenheight()
        width = root.winfo_width() or 338
        height = root.winfo_height() or 112
        x = max(10, sw - width - 18)
        y = max(10, sh - height - 68)
        root.geometry(f"{{width}}x{{height}}+{{x}}+{{y}}")
    except Exception:
        pass
def _no_activate():
    try:
        import ctypes
        SWP_NOSIZE = 0x0001
        SWP_NOMOVE = 0x0002
        SWP_NOZORDER = 0x0004
        SWP_NOACTIVATE = 0x0010
        SWP_SHOWWINDOW = 0x0040
        ctypes.windll.user32.SetWindowPos(
            int(root.winfo_id()),
            0,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW,
        )
    except Exception:
        pass
families = {{str(name).strip().lower(): str(name) for name in tkfont.families(root)}}
font_family = families.get("tahoma", "Tahoma")
root.option_add("*Font", (font_family, 9))
card = tk.Frame(root, bg="white", highlightbackground="#D9D9D9", highlightthickness=1)
card.pack(fill="both", expand=True)
accent = tk.Frame(card, bg={accent_js}, width=8)
accent.pack(side="left", fill="y")
body = tk.Frame(card, bg="white", padx=10, pady=8)
body.pack(side="left", fill="both", expand=True)
top = tk.Frame(body, bg="white")
top.pack(fill="x")
tk.Label(top, text={badge_js}, bg="white", fg={accent_js}, font=(font_family, 8, "bold")).pack(side="left")
tk.Label(top, text={title_js}, bg="white", fg="#1F1F1F", font=(font_family, 9, "bold")).pack(side="left", padx=(8, 0))
close_btn = tk.Label(top, text="x", bg="white", fg="#6B7280", cursor="hand2", font=(font_family, 9, "bold"))
close_btn.pack(side="right")
stage_lbl = tk.Label(body, text={stage_js}, bg="white", fg="#374151", justify="left", anchor="w", font=(font_family, 9, "bold"))
stage_lbl.pack(fill="x", pady=(6, 0))
progress_lbl = tk.Label(body, text={progress_js}, bg="white", fg={accent_js}, justify="left", anchor="w", font=(font_family, 9, "bold"))
progress_lbl.pack(fill="x", pady=(2, 0))
summary_lbl = tk.Label(body, text={message_js}, bg="white", fg="#2F2F2F", justify="left", wraplength=288, anchor="w")
summary_lbl.pack(fill="x", pady=(4, 0))
hint_var = tk.StringVar(value={hint_js})
hint_lbl = tk.Label(body, textvariable=hint_var, bg="white", fg="#6B7280", justify="left", anchor="w", font=(font_family, 8))
hint_lbl.pack(fill="x", pady=(4, 0))
detail_var = tk.StringVar(value="")
detail_lbl = tk.Label(body, textvariable=detail_var, bg="white", fg="#4B5563", justify="left", wraplength=288, anchor="w")
expanded = {{"value": False, "pinned": False}}
def _render():
    if expanded["value"]:
        detail_var.set({detail_js})
        if not detail_lbl.winfo_manager():
            detail_lbl.pack(fill="x", pady=(4, 0))
        hint_var.set("Click to collapse | Click de thu gon")
        root.geometry("338x182+0+0")
    else:
        detail_var.set("")
        if detail_lbl.winfo_manager():
            detail_lbl.pack_forget()
        hint_var.set({hint_js})
        root.geometry("338x112+0+0")
    _place()
def _toggle(_event=None):
    expanded["pinned"] = not expanded["pinned"]
    expanded["value"] = expanded["pinned"]
    _render()
def _hover_in(_event=None):
    if not expanded["pinned"]:
        expanded["value"] = True
        _render()
def _hover_out(_event=None):
    if not expanded["pinned"]:
        expanded["value"] = False
        _render()
for widget in (card, body, top, stage_lbl, progress_lbl, summary_lbl, hint_lbl):
    widget.bind("<Enter>", _hover_in)
    widget.bind("<Leave>", _hover_out)
    widget.bind("<Button-1>", _toggle)
close_btn.bind("<Button-1>", lambda _e: root.destroy())
root.bind_all("<Escape>", lambda _e: root.destroy())
root.after(0, _place)
for delay in (10, 120, 450, 1200):
    root.after(delay, _no_activate)
root.after({duration_js} * 1000, root.destroy)
root.mainloop()
"""
    try:
        py_exec = _resolve_real_python_executable(gui=True)
        subprocess.Popen(
            [py_exec, "-X", "utf8", "-c", code],
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            close_fds=True,
        )
    except Exception:
        pass


def notify_user(message: str, level: str = "INFO"):
    import sys
    import builtins
    import time

    level = (level or "INFO").upper()
    level_prefix = {
        "SUCCESS": "[SUCCESS]",
        "ERROR": "[ERROR]",
        "WARNING": "[WARNING]",
        "INFO": "[INFO]",
    }.get(level, "[INFO]")

    formatted_msg = f"{level_prefix} [STC Notify] {message}"
    if level == "ERROR":
        logger.error(formatted_msg)
    elif level == "WARNING":
        logger.warning(formatted_msg)
    else:
        logger.info(formatted_msg)

    try:
        sys.stdout.buffer.write(f"{formatted_msg}\n".encode("utf-8"))
        sys.stdout.buffer.flush()
    except Exception:
        pass

    try:
        snapshot_ctx = _build_status_context(message, level)
        snapshot_ctx["updated_at"] = time.time()
        _write_status_snapshot(snapshot_ctx)
    except Exception:
        pass

    try:
        _emit_status_toast(message, level=level)
    except Exception:
        pass

    widget = getattr(builtins, "widget_instance", None)
    if widget is not None:
        try:
            msg_lower = message.lower()
            main_kw = [
                "quÃ©t",
                "táº£i",
                "download",
                "láº­t trang",
                "xuáº¥t",
                "hoÃ n táº¥t",
                "káº¿t thÃºc",
                "cáº£nh bÃ¡o",
                "lá»—i",
                "tÃ¬m tháº¥y",
                "khá»Ÿi Ä‘á»™ng",
                "Ä‘Äƒng nháº­p",
                "má»Ÿ menu",
                "resume",
                "quarantine",
                "bá» qua",
            ]
            if hasattr(widget, "log"):
                widget.log(formatted_msg, level=level)
            else:
                if level == "ERROR":
                    widget.update(status=message)
                elif level == "WARNING":
                    widget.update(status=message)
                elif any(k in msg_lower for k in main_kw):
                    widget.update(status=message)
                else:
                    widget.update(detail=message)

            if hasattr(widget, "set_status") and (
                level in {"ERROR", "WARNING"} or any(k in msg_lower for k in main_kw)
            ):
                widget.set_status(message, level=level)
        except Exception:
            pass


def get_global_output_path(stc_work_dir: str) -> str:
    path_file = os.path.join(stc_work_dir, "global_output_path.txt")
    if os.path.exists(path_file):
        with open(path_file, "r", encoding="utf-8") as f:
            return f.read().strip()
    return ""


def set_global_output_path(stc_work_dir: str, path: str):
    path_file = os.path.join(stc_work_dir, "global_output_path.txt")
    try:
        os.makedirs(os.path.dirname(path_file), exist_ok=True)
        with open(path_file, "w", encoding="utf-8") as f:
            f.write(path.strip())
    except Exception as exc:
        logger.warning(
            "[State] KhÃ´ng thá»ƒ ghi global_output_path.txt, tiáº¿p tá»¥c khÃ´ng lÆ°u pointer: %s", exc
        )


import queue  # noqa: E402
import threading  # noqa: E402
import tkinter as tk  # noqa: E402
from tkinter import ttk  # noqa: E402
from tkinter.scrolledtext import ScrolledText  # noqa: E402


class STCMiniProgress:
    def __init__(self, title="STC Progress"):
        self.queue = queue.Queue()
        self.thread = threading.Thread(target=self._run_gui, args=(title,), daemon=True)
        self.thread.start()

    def _run_gui(self, title):
        try:
            self.root = tk.Tk()
        except Exception as exc:
            logger.warning("[Progress] Tk GUI unavailable, falling back to headless mode: %s", exc)
            self.root = None
            return

        self.root.title(title)
        self.root.geometry("330x240+10+10")
        self.root.minsize(300, 200)
        try:
            self.root.attributes("-topmost", False)
            self.root.after(250, lambda: self.root.attributes("-topmost", False))
        except Exception:
            pass
        try:
            self.root.after(120, self.root.iconify)
        except Exception:
            pass
        self.root.protocol("WM_DELETE_WINDOW", self._on_closing)

        self._log_lines = 0
        self._status_text = "Khá»Ÿi táº¡o..."
        self._metrics_text = ""
        self._font_family = _preferred_ui_font_family(self.root)

        self.root.option_add("*Font", (self._font_family, 11))

        self.lbl_status = tk.Label(
            self.root,
            text=self._status_text,
            wraplength=290,
            font=(self._font_family, 11),
            justify="left",
            anchor="w",
            height=2,
        )
        self.lbl_status.pack(pady=(4, 1), padx=6, fill="x")

        self.lbl_metrics = tk.Label(
            self.root,
            text=self._metrics_text,
            wraplength=290,
            font=(self._font_family, 11),
            justify="left",
            anchor="w",
        )
        self.lbl_metrics.pack(pady=(0, 4), padx=6, fill="x")

        self.progress = ttk.Progressbar(
            self.root, orient="horizontal", length=300, mode="determinate"
        )
        self.progress.pack(pady=0, padx=6, fill="x")

        self.txt_log = ScrolledText(
            self.root,
            wrap="word",
            height=5,
            width=36,
            font=(self._font_family, 11),
        )
        self.txt_log.pack(pady=(4, 4), padx=6, fill="both", expand=True)
        self.txt_log.configure(state="disabled")
        self.txt_log.tag_configure("INFO", foreground="#1f2937")
        self.txt_log.tag_configure("SUCCESS", foreground="#0f7b0f")
        self.txt_log.tag_configure("WARNING", foreground="#b45309")
        self.txt_log.tag_configure("ERROR", foreground="#b91c1c")
        self.txt_log.tag_configure("DEBUG", foreground="#4b5563")

        self.root.after(100, self._check_queue)
        self.root.mainloop()

    def _on_closing(self):
        self.root.destroy()

    def _append_log_line(self, text: str, level: str = "INFO") -> None:
        if not text or self.root is None:
            return
        level_tag = (level or "INFO").upper()
        if level_tag not in ("INFO", "SUCCESS", "WARNING", "ERROR", "DEBUG"):
            level_tag = "INFO"
        self.txt_log.configure(state="normal")
        if self._log_lines > 0:
            self.txt_log.insert("end", "\n")
        self.txt_log.insert("end", text.rstrip(), level_tag)
        self._log_lines += max(1, text.count("\n") + 1)
        if self._log_lines > 500:
            self.txt_log.delete("1.0", "101.0")
            self._log_lines = max(0, self._log_lines - 100)
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")

    def _check_queue(self):
        try:
            while True:
                msg = self.queue.get_nowait()
                typ = msg.get("type")
                if typ == "update":
                    if "text" in msg and msg["text"]:
                        self.lbl_metrics.config(text=msg["text"])
                        self._metrics_text = msg["text"]
                    if "value" in msg:
                        self.progress["mode"] = "determinate"
                        self.progress["value"] = msg["value"]
                    if "maximum" in msg:
                        self.progress["maximum"] = msg["maximum"]
                elif typ == "status":
                    text = msg.get("text", "")
                    if text:
                        self.lbl_status.config(text=text)
                        self._status_text = text
                elif typ == "metrics":
                    text = msg.get("text", "")
                    if text:
                        self.lbl_metrics.config(text=text)
                        self._metrics_text = text
                elif typ == "log":
                    self._append_log_line(msg.get("text", ""), msg.get("level", "INFO"))
                elif typ == "indeterminate":
                    self.progress["mode"] = "indeterminate"
                    self.progress.start(10)
                    text = msg.get("text", "")
                    if text:
                        self.lbl_metrics.config(text=text)
                        self._metrics_text = text
                elif typ == "stop":
                    self.progress.stop()
                    self.progress["mode"] = "determinate"
                elif typ == "close":
                    try:
                        self.root.quit()
                    except Exception:
                        pass
                    return
        except queue.Empty:
            pass
        try:
            self.root.after(100, self._check_queue)
        except Exception:
            pass

    def update(self, current, total, text=None):
        self.queue.put({"type": "update", "value": current, "maximum": total, "text": text})

    def set_status(self, text, level: str = "INFO"):
        self.queue.put({"type": "status", "text": text, "level": level})

    def set_metrics(self, text):
        self.queue.put({"type": "metrics", "text": text})

    def log(self, text, level: str = "INFO"):
        self.queue.put({"type": "log", "text": text, "level": level})

    def indeterminate(self, text=None):
        msg = {"type": "indeterminate"}
        if text:
            msg["text"] = text
        self.queue.put(msg)

    def close(self):
        self.queue.put({"type": "close"})

