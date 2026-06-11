# -*- coding: utf-8 -*-
"""
daily_task_vb_di.py â€” STC Portal Â· Scrape VÄƒn Báº£n Äi (3 phases)
=================================================================

LUá»’NG Tá»”NG QUÃT
----------------
  [1] Khá»Ÿi táº¡o   : load config, táº¡o thÆ° má»¥c, load checkpoint resume
  [2] Browser     : launch Chromium, cháº·n noise (image/font/css)
  [3] Login       : Ä‘Äƒng nháº­p username/password (hoáº·c chá» manual 5 phÃºt)
  [4] Phase loop  : láº·p qua 3 section VB Äi:
        Phase A â€” VÄƒn Báº£n Äi Cáº§n Xá»­ LÃ½
        Phase B â€” VÄƒn Báº£n Äi Cáº§n PhÃ¡t HÃ nh
        Phase C â€” VÄƒn Báº£n Äi ÄÃ£ Xá»­ LÃ½
      Má»—i phase:
        [4a] Navigate  : click menu section tÆ°Æ¡ng á»©ng
        [4b] Auto-map  : tá»± Ä‘á»™ng detect táº¥t cáº£ header columns cá»§a báº£ng
        [4c] Scrape    : phÃ¢n trang, extract toÃ n bá»™ rows
        [4d] Checkpoint: lÆ°u sau má»—i page (crash-safe)
  [5] Export      : ghi Excel multi-sheet (1 sheet/phase + 1 sheet Tá»•ng Há»£p)
  [6] Log         : ghi run log + checkpoint final

NOTE: SCRAPE ONLY â€” khÃ´ng táº£i file Ä‘Ã­nh kÃ¨m.
"""

import asyncio
import contextlib
import json
import logging
import os
import re
import socket
import sys
import threading
import time
import unicodedata
from copy import deepcopy, copy as shallow_copy
from datetime import datetime, date, timedelta
from typing import Any, Optional

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

os.environ.setdefault(
    "PLAYWRIGHT_BROWSERS_PATH",
    os.path.join(
        os.environ.get("LOCALAPPDATA", os.path.expanduser("~")),
        "STC_AI_RUNTIME",
        "task_daily_vb_di",
        ".ms-playwright",
    ),
)

from playwright.async_api import Page, async_playwright

from utils import (
    STCSoftStopRequested,
    lean_raw_value,
    load_checkpoint,
    load_config,
    logger,
    resolve_config_path,
    save_checkpoint,
)

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
_TASK_NAME        = "VB_DI"
_FOLDER_TEMPLATE  = "VBDI_{YearYY}"
_RECORD_ID_PREFIX = "VBDI"
_CHECKPOINT_FILE  = "checkpoint_vb_di.json"
_RUN_LOCK_FILE    = os.path.join("runtime", "main_flow.lock.json")
_RUN_LOCK_STALE_SEC = 180

# ---------------------------------------------------------------------------
# 3 scrape phases - one per VB Di section
# TODO: Update menu_texts / url_signals after live portal inspection
# ---------------------------------------------------------------------------
_PHASES = [
    {
        "id":            "can_xu_ly",
        "phase_code":    "A",
        "flow_role":     "draft_latest",
        "label":         "Văn bản đi cần xử lý / Outgoing Docs Needing Action",
        "menu_texts":    ["van ban di can xu ly", "cần xử lý", "can xu ly", "Can Xu Ly"],   # tried in order
        "href_hints":    ["6yXl=vanban_di", "m2795"],
        "menu_js_fallbacks": [
            "link(\"m2795\",\"DBny4Y9y4B1Y4B1V5EalCEbvTt9y4B1Y4B1V5Eal6B1a53W.\",\"\",\" \",0,0,\"&4c9lTFLwDctm=2&6yXl=vanban_di&TFbm5B5xCcLw6B9k=0\");",
        ],
        "url_signal":    "can_xu_ly",          # TODO: confirm exact URL fragment
        "sheet_name":    "Văn bản đi cần xử lý",
        "sheet_name_en": "Outgoing Docs Needing Action",
        "record_suffix": "CXL",
    },
    {
        "id":            "can_phat_hanh",
        "phase_code":    "B",
        "flow_role":     "draft_latest",
        "label":         "Văn bản đi đã phát hành / Issued Outgoing Docs",
        "menu_texts":    ["van ban di can phat hanh", "cần phát hành", "đã phát hành", "da phat hanh", "can phat hanh", "Can Phat Hanh"],
        "href_hints":    ["6yXl=vanban_di_da_banhanh", "m2796"],
        "menu_js_fallbacks": [
            "link(\"m2796\",\"DBny4Y9y4B1Y4B1V5EalCEbvTt9y4B1Y4B1V5Eal6B1a53W.\",\"\",\" \",0,0,\"&4c9lTFLwDctm=2&6yXl=vanban_di_da_banhanh&TFbm5B5xCcLw6B9k=0\");",
        ],
        "url_signal":    "can_phat_hanh",      # TODO: confirm
        "sheet_name":    "Văn bản đi đã phát hành",
        "sheet_name_en": "Issued Outgoing Docs",
        "record_suffix": "DPH",
    },
    {
        "id":            "da_xu_ly",
        "phase_code":    "C",
        "flow_role":     "official_append",
        "label":         "Văn bản đi đã xử lý / Processed Outgoing Docs",
        "menu_texts":    ["van ban di da xu ly", "đã xử lý", "da xu ly", "Da Xu Ly"],
        "href_hints":    ["CE9X635XCcHXCW..=2", "m2797"],
        "menu_js_fallbacks": [
            "link(\"m2797\",\"DBny4Y9aDx9y4B1V4ctkJybk5EA0\",\"\",\" \",0,0,\"&4c9lTFLwDctm=2&6yXl=VAN_BAN_DA_XU_LY&CE9X635XCcHXCW..=2&TFbm5B5xCcLw6B9k=0\");",
        ],
        "url_signal":    "da_xu_ly",           # TODO: confirm
        "sheet_name":    "Văn bản đi đã xử lý",
        "sheet_name_en": "Processed Outgoing Docs",
        "record_suffix": "DXL",
    },
]

# ---------------------------------------------------------------------------
# Known column header renames (portal text -> canonical column key)
# Auto-detection will find ALL columns; this dict normalizes known variants.
# TODO: Update after live portal inspection confirms exact header text.
# ---------------------------------------------------------------------------
_HEADER_RENAMES: dict[str, str] = {
    "Số đi":                "Số đi",
    "So di":                "Số đi",
    "SỐ ĐI":                "Số đi",
    "Ngày ban hành":        "Ngày ban hành",
    "Ngày BH":              "Ngày ban hành",
    "Ngay ban hanh":        "Ngày ban hành",
    "Ngày":                 "Ngày ban hành",
    "Ký hiệu":              "Ký hiệu",
    "Số ký hiệu":           "Ký hiệu",
    "Ky hieu":              "Ký hiệu",
    "Trích yếu":            "Trích yếu",
    "Trich yeu":            "Trích yếu",
    "Trích yếu nội dung":   "Trích yếu",
    "Nơi nhận":             "Nơi nhận",
    "Noi nhan":             "Nơi nhận",
    "Cơ quan nhận":         "Nơi nhận",
    "Người ký":             "Người ký",
    "Nguoi ky":             "Người ký",
    "Người ký duyệt":       "Người ký",
    "Hình thức":            "Hình thức",
    "Hinh thuc":            "Hình thức",
    "Loại văn bản":         "Hình thức",
    "Tình trạng":           "Tình trạng",
    "Trạng thái":           "Tình trạng",
    "Tinh trang":           "Tình trạng",
    "Hạn xử lý":            "Hạn xử lý",
    "Han xu ly":            "Hạn xử lý",
    "Ngày phát hành":       "Ngày phát hành",
    "Ngay phat hanh":       "Ngày phát hành",
    "Người soạn":           "Người soạn",
    "Đơn vị soạn":          "Đơn vị soạn",
    "Số trang":             "Số trang",
    "Họ tên cá nhân/đơn vị": "Họ tên cá nhân/đơn vị",
    "Tên cá nhân/đơn vị":   "Tên cá nhân/đơn vị",
    "Vai trò":              "Vai trò",
    "Thứ tự":               "Thứ tự",
    "Chọn":                 "Chọn",
}

# Base columns always present. Extra auto-detected columns appended after.
_BASE_COLUMNS = [
    "STT",
    "Số đi",
    "Ngày ban hành",
    "Ký hiệu",
    "Trích yếu",
    "Nơi nhận",
    "Người ký",
    "Hình thức",
    "Tình trạng",
]
_TAIL_COLUMNS = ["tracelog", "Nguồn", "Record ID"]

_DISPLAY_HEADERS: dict[str, str] = {
    "STT": "STT / Seq.",
    "Sheet": "Sheet / Trang dữ liệu",
    "Sheet EN": "Sheet EN / Tên tiếng Anh",
    "Số đi": "Số đi / Outgoing No.",
    "Ngày ban hành": "Ngày ban hành / Issue Date",
    "Ký hiệu": "Ký hiệu / Reference Code",
    "Trích yếu": "Trích yếu / Summary",
    "Nơi nhận": "Nơi nhận / Recipients",
    "Người ký": "Người ký / Signer",
    "Hình thức": "Hình thức / Document Type",
    "Tình trạng": "Tình trạng / Status",
    "Hạn xử lý": "Hạn xử lý / Due Date",
    "Ngày phát hành": "Ngày phát hành / Release Date",
    "Người soạn": "Người soạn / Drafter",
    "Đơn vị soạn": "Đơn vị soạn / Drafting Unit",
    "Số trang": "Số trang / Pages",
    "Họ tên cá nhân/đơn vị": "Họ tên cá nhân/đơn vị / Person or Unit",
    "Tên cá nhân/đơn vị": "Tên cá nhân/đơn vị / Person or Unit",
    "Vai trò": "Vai trò / Role",
    "Thứ tự": "Thứ tự / Order",
    "Chọn": "Chọn / Select",
    "Search Key": "Search Key / Từ khóa tra cứu",
    "tracelog": "tracelog / Trace Log",
    "Nguồn": "Nguồn / Source",
    "Record ID": "Record ID",
}

# DataTable / portal selectors
# TODO: Fill exact selectors from live portal inspection
_SEL = {
    "table":        "table.dataTable",
    "table_alt":    "table[id*='tbl'], table[id*='grid']",
    "vbdi_list":    "#div_data_list #tabale_dsvb",
    "vbdi_list_alt":"#div_data_list #dt_basic, #dt_basic",
    "vbdi_list_host":"#div_data_list",
    "next_btn":     ".paginate_button.next:not(.disabled)",
    "prev_btn":     ".paginate_button.previous:not(.disabled)",
    "page_info":    ".dataTables_info",
    "rows_select":  "select[name$='_length']",
    "processing":   ".dataTables_processing",
    "no_data":      "td.dataTables_empty",
}


def _normalize_token(raw: object) -> str:
    """Accent-insensitive token for loose portal text matching."""
    text = lean_raw_value(raw)
    if not text:
        return ""
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.lower()
    text = text.replace("đ", "d")
    return re.sub(r"[^a-z0-9]+", "", text)


def _scope_candidates(page: Page) -> list[Any]:
    scopes: list[Any] = [page]
    for frame in getattr(page, "frames", []):
        if frame not in scopes:
            scopes.append(frame)
    return scopes


async def _scope_has_table(scope: Any) -> bool:
    selectors = [
        _SEL["vbdi_list"],
        _SEL["vbdi_list_alt"],
        _SEL["vbdi_list_host"],
        _SEL["table"],
        _SEL["table_alt"],
        ".dataTables_wrapper",
        ".dataTables_info",
        f"{_SEL['table']} tbody tr",
        "table",
    ]
    try:
        return bool(
            await scope.evaluate(
                """(selectorList) => {
                    const q = (sel) => {
                        try { return document.querySelector(sel); } catch (e) { return null; }
                    };
                    return selectorList.some((sel) => !!q(sel));
                }""",
                selectors,
            )
        )
    except Exception:
        return False


async def _resolve_table_scope(page: Page, timeout_ms: int = 2500) -> Optional[Any]:
    """Find a page/frame scope that currently contains the DataTable."""
    deadline = time.monotonic() + max(0.2, timeout_ms / 1000.0)
    while time.monotonic() < deadline:
        for scope in _scope_candidates(page):
            if await _scope_has_table(scope):
                return scope
        await asyncio.sleep(0.2)
    return None

# ---------------------------------------------------------------------------
# Layout helpers
# ---------------------------------------------------------------------------

def _layout_dirs() -> tuple[str, str, str]:
    script_dir = os.path.dirname(os.path.abspath(__file__))
    return script_dir, script_dir, os.path.dirname(script_dir)


def _run_lock_path() -> str:
    script_dir, _, _ = _layout_dirs()
    return os.path.join(script_dir, _RUN_LOCK_FILE)


def _write_json_atomic(path: str, payload: dict) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    temp_path = f"{path}.{os.getpid()}.{int(time.time() * 1000)}.tmp"
    with open(temp_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
        f.flush()
        try:
            os.fsync(f.fileno())
        except Exception:
            pass
    os.replace(temp_path, path)


def _read_run_lock(path: str) -> dict:
    if not os.path.exists(path):
        return {}
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _run_lock_is_active(lock_payload: dict, *, now_ts: float | None = None) -> bool:
    if not isinstance(lock_payload, dict):
        return False
    if lean_raw_value(lock_payload.get("status", "")).lower() != "running":
        return False
    try:
        heartbeat_ts = float(lock_payload.get("last_heartbeat_ts"))
    except Exception:
        return False
    current_ts = now_ts if now_ts is not None else time.time()
    return (current_ts - heartbeat_ts) <= _RUN_LOCK_STALE_SEC


class _MainFlowRunLock:
    def __init__(self, phase_ids: list[str]) -> None:
        self.path = _run_lock_path()
        self.phase_ids = list(phase_ids)
        self.machine = socket.gethostname()
        self.pid = os.getpid()
        self.run_id = f"{self.machine}-{self.pid}-{int(time.time())}"
        self.started_at = datetime.now().isoformat(timespec="seconds")
        self._stop = threading.Event()
        self._thread: threading.Thread | None = None

    def _payload(self, status: str) -> dict:
        now = datetime.now()
        return {
            "status": status,
            "task": _TASK_NAME,
            "run_id": self.run_id,
            "machine": self.machine,
            "pid": self.pid,
            "phase_ids": self.phase_ids,
            "started_at": self.started_at,
            "last_heartbeat": now.isoformat(timespec="seconds"),
            "last_heartbeat_ts": time.time(),
        }

    def acquire(self) -> None:
        current = _read_run_lock(self.path)
        if _run_lock_is_active(current):
            raise RuntimeError(
                "Main flow already running"
                f" on {current.get('machine', 'unknown')} (pid {current.get('pid', '?')})."
            )
        _write_json_atomic(self.path, self._payload("running"))
        self._thread = threading.Thread(target=self._heartbeat_loop, daemon=True)
        self._thread.start()

    def _heartbeat_loop(self) -> None:
        while not self._stop.wait(5.0):
            with contextlib.suppress(Exception):
                _write_json_atomic(self.path, self._payload("running"))

    def release(self, status: str = "finished") -> None:
        self._stop.set()
        if self._thread is not None:
            self._thread.join(timeout=1.0)
        with contextlib.suppress(Exception):
            current = _read_run_lock(self.path)
            if current.get("run_id") == self.run_id:
                _write_json_atomic(self.path, self._payload(status))


def _year_bucket(output_root: str) -> str:
    yy = datetime.now().strftime("%y")
    folder = _FOLDER_TEMPLATE.replace("{YearYY}", yy)
    path = os.path.join(output_root, folder)
    os.makedirs(path, exist_ok=True)
    return path


# ---------------------------------------------------------------------------
# Browser helpers
# ---------------------------------------------------------------------------

async def _block_noise(page: Page) -> None:
    await page.route(
        "**/*",
        lambda route: route.abort()
        if route.request.resource_type in {"image", "media", "font", "stylesheet"}
        else route.continue_(),
    )


async def _safe_dismiss_dialog(dialog: Any) -> None:
    try:
        message = lean_raw_value(getattr(dialog, "message", ""))
    except Exception:
        message = ""
    try:
        logger.info("Portal dialog detected%s", f": {message[:160]}" if message else "")
        await dialog.dismiss()
    except Exception as exc:
        logger.warning("Dialog dismiss skipped: %s", exc)


async def _stabilize_vbdi_runtime(scope: Any) -> None:
    """Patch known-missing globals so portal inline scripts do not abort list loading."""
    try:
        await scope.evaluate(
            """() => {
                try {
                    if (typeof window.oldIT === 'undefined') window.oldIT = {};
                    if (typeof window.it === 'undefined') window.it = {};
                    if (typeof window.doc_id_click === 'undefined') window.doc_id_click = '';
                    if (typeof window.v_cur_page === 'undefined') window.v_cur_page = 1;
                    if (typeof window.isUpdateHoSo === 'undefined') window.isUpdateHoSo = false;
                } catch (e) {}
            }"""
        )
    except Exception:
        pass


async def _scope_has_vbdi_result_surface(scope: Any) -> bool:
    try:
        return bool(
            await scope.evaluate(
                """() => {
                    const listHost = document.querySelector('#div_data_list');
                    const listTable = document.querySelector('#div_data_list #tabale_dsvb, #div_data_list #dt_basic, #dt_basic');
                    if (listTable) return true;
                    if (!listHost) return false;
                    const text = String(listHost.innerText || listHost.textContent || '').trim().toLowerCase();
                    const pageObj = window.page || {};
                    if ((Number(pageObj.totalRec || 0) || 0) > 0 && text.includes('stt')) return true;
                    return !!text && (
                        text.includes('không tìm thấy dữ liệu')
                        || text.includes('khong tim thay du lieu')
                        || text.includes('no data')
                    );
                }"""
            )
        )
    except Exception:
        return False


async def _vbdi_list_state(scope: Any) -> dict:
    try:
        state = await scope.evaluate(
            """() => {
                const listHost = document.querySelector('#div_data_list');
                const listTable = document.querySelector('#div_data_list #tabale_dsvb, #div_data_list #dt_basic, #dt_basic');
                const hostText = String(listHost ? (listHost.innerText || listHost.textContent || '') : '').trim();
                const tbodyRows = listTable ? Array.from(listTable.querySelectorAll('tbody tr')) : [];
                const rows = tbodyRows.filter((row) => !row.querySelector('td.dataTables_empty'));
                const firstRowKey = rows.length
                    ? String(rows[0].innerText || rows[0].textContent || '').trim().slice(0, 240)
                    : '';
                const headers = listTable
                    ? Array.from(listTable.querySelectorAll('thead th, thead td'))
                        .map((cell) => String(cell.innerText || cell.textContent || '').trim())
                        .filter(Boolean)
                    : [];
                const pageObj = window.page || {};
                const infoNode = document.querySelector('.dataTables_info');
                const infoText = String(infoNode ? (infoNode.innerText || infoNode.textContent || '') : '').trim();
                const activeNode =
                    document.querySelector('.paginate_button.current, .pagination li.active a, .pagination li.active span, li.paginate_button.active a');
                const activePageText = String(activeNode ? (activeNode.innerText || activeNode.textContent || '') : '').trim();
                const numericPageNodes = Array.from(document.querySelectorAll(
                    '.paginate_button, .pagination li a, .pagination li span'
                ));
                const numericPages = numericPageNodes
                    .map((node) => String(node.innerText || node.textContent || '').trim())
                    .filter((text) => /^\\d+$/.test(text))
                    .map((text) => Number(text) || 0)
                    .filter((value) => value > 0);
                const nextNode = document.querySelector(
                    '.paginate_button.next, #dataTables_next, li#dataTables_next, .pagination li.next, .pagination li:last-child'
                );
                const nextMeta = String(nextNode ? `${nextNode.className || ''} ${nextNode.getAttribute?.('aria-disabled') || ''}` : '').toLowerCase();
                return {
                    hasHost: !!listHost,
                    hasTable: !!listTable,
                    hostText: hostText.slice(0, 1200),
                    headerCount: headers.length,
                    headers,
                    tbodyRowCount: tbodyRows.length,
                    rowCount: rows.length,
                    firstRowKey,
                    currentPage: Number(pageObj.curr_page || 0) || 0,
                    totalPages: Number(pageObj.totalPage || 0) || 0,
                    totalRec: Number(pageObj.totalRec || 0) || 0,
                    pageRec: Number(pageObj.page_rec || 0) || 0,
                    currentPageDom: Number(activePageText || 0) || 0,
                    totalPagesDom: numericPages.length ? Math.max(...numericPages) : 0,
                    nextDisabled: /disabled|true/.test(nextMeta),
                    infoText: infoText.slice(0, 400),
                    typeget: String(window.typeget || ''),
                    searchBtnDisabled: !!document.querySelector('#vbdi_btnSearchVB[disabled]'),
                };
            }"""
        )
        return state if isinstance(state, dict) else {}
    except Exception:
        return {}


async def _kick_vbdi_result_list(page: Page, phase: dict) -> bool:
    label = phase.get("label", phase.get("id", ""))
    for scope in _scope_candidates(page):
        await _stabilize_vbdi_runtime(scope)
        try:
            kicked = await scope.evaluate(
                """() => {
                    try {
                        if (typeof window.typeget !== 'string' || !window.typeget) {
                            const kho = document.querySelector('#hide_kho');
                            if (kho && kho.value) window.typeget = String(kho.value || '');
                        }
                    } catch (e) {}
                    try {
                        if (typeof window.vbdi_quickSearch === 'function') {
                            window.vbdi_quickSearch(true);
                            return 'vbdi_quickSearch';
                        }
                    } catch (e) {}
                    try {
                        if (typeof window.getListPaging === 'function' && typeof window.typeget !== 'undefined') {
                            window.getListPaging(window.typeget);
                            return 'getListPaging';
                        }
                    } catch (e) {}
                    try {
                        if (typeof window.getList === 'function') {
                            window.getList();
                            return 'getList';
                        }
                    } catch (e) {}
                    return '';
                }"""
            )
        except Exception:
            kicked = ""
        kicked = lean_raw_value(kicked)
        if kicked:
            logger.info("Phase [%s] kicked VB Di list runtime via %s", label, kicked)
            return True
    return False


async def _ensure_vbdi_result_list(page: Page, phase: dict, timeout_ms: int = 20000) -> bool:
    label = phase.get("label", phase.get("id", ""))
    deadline = time.monotonic() + max(3.0, timeout_ms / 1000.0)
    kicked = False
    last_state: dict[str, Any] = {}

    while time.monotonic() < deadline:
        for scope in _scope_candidates(page):
            await _stabilize_vbdi_runtime(scope)
            if await _scope_has_vbdi_result_surface(scope):
                state = await _vbdi_list_state(scope)
                logger.info(
                    "Phase [%s] VB Di list surface ready: rows=%s total=%s pages=%s headers=%s",
                    label,
                    state.get("rowCount", 0),
                    state.get("totalRec", 0),
                    state.get("totalPages", 0),
                    state.get("headers", []),
                )
                return True
            probe_state = await _vbdi_list_state(scope)
            if probe_state.get("hasHost"):
                last_state = probe_state
        if not kicked:
            kicked = await _kick_vbdi_result_list(page, phase)
        try:
            await page.wait_for_load_state("domcontentloaded", timeout=1200)
        except Exception:
            pass
        await asyncio.sleep(0.6)

    if last_state:
        logger.warning("Phase [%s] VB Di list surface not ready: %s", label, last_state)
    return False


async def _wait_table(scope: Any, timeout_ms: int = 15000) -> bool:
    try:
        await scope.wait_for_selector(
            f"{_SEL['vbdi_list']}, {_SEL['vbdi_list_alt']}, {_SEL['table']}",
            state="visible",
            timeout=timeout_ms,
        )
        try:
            await scope.wait_for_selector(_SEL["processing"], state="hidden", timeout=5000)
        except Exception:
            pass
        await asyncio.sleep(0.6)
        return True
    except Exception:
        # Try alternative table selector
        try:
            await scope.wait_for_selector(_SEL["table_alt"], state="visible", timeout=3000)
            return True
        except Exception:
            return False


async def _wait_table_any(page: Page, timeout_ms: int = 15000) -> Optional[Any]:
    """Wait for a DataTable in either the main page or an inner frame."""
    deadline = time.monotonic() + max(0.2, timeout_ms / 1000.0)
    while time.monotonic() < deadline:
        for scope in _scope_candidates(page):
            remaining_ms = int(max(300, (deadline - time.monotonic()) * 1000))
            if await _wait_table(scope, timeout_ms=min(2000, remaining_ms)):
                return scope
        await asyncio.sleep(0.2)
    return None


async def _read_table_headers(scope: Any) -> list[str]:
    try:
        headers = await scope.evaluate(
            """() => {
                const normalize = (value) => String(value || '')
                    .normalize('NFD')
                    .replace(/[\\u0300-\\u036f]/g, '')
                    .toLowerCase()
                    .replace(/đ/g, 'd')
                    .replace(/[^a-z0-9]+/g, '');
                const tables = Array.from(document.querySelectorAll('table'));
                let best = null;
                for (const table of tables) {
                    const headers = Array.from(table.querySelectorAll('thead th, thead td'))
                        .map((h) => (h.innerText || h.textContent || '').trim())
                        .filter(Boolean);
                    const rows = Array.from(table.querySelectorAll('tbody tr')).filter(
                        (row) => !row.querySelector('td.dataTables_empty')
                    );
                    const headerNorm = headers.map(normalize);
                    const id = String(table.id || '').toLowerCase();
                    const cls = String(table.className || '').toLowerCase();
                    const visible = !!(table.offsetParent || table.getClientRects().length);
                    let score = 0;
                    if (visible) score += 200;
                    if (id === 'tabale_dsvb') score += 900;
                    if (id === 'dt_basic') score += 880;
                    if (table.closest('#div_data_list')) score += 700;
                    if (id === 'dt_basic') score += 500;
                    if (id.includes('dt_basic')) score += 450;
                    if (cls.includes('datatable')) score += 120;
                    if (rows.length) score += Math.min(150, rows.length);
                    if (rows.some((row) => row.getAttribute('flyid') || row.getAttribute('FlyID'))) score += 300;
                    if (rows.some((row) => row.getAttribute('tridrecord'))) score += 450;
                    if (headerNorm.some((h) => ['sodi', 'ngaybanhanh', 'kyhieu', 'trichyeu', 'tinhtrang'].includes(h))) score += 350;
                    if (headerNorm.some((h) => h.includes('tencanhandonvi') || h.includes('hotencanhandonvi'))) score += 180;
                    if (headerNorm.includes('vaitro')) score += 120;
                    if (headerNorm.includes('thutu')) score += 100;
                    if (headerNorm.includes('hanxuly')) score += 120;
                    if (headerNorm.includes('chon')) score += 40;
                    if (id === 'tbl_user_unit') score -= 180;
                    if (id === 'dt_ds_danhba') score -= 300;
                    if (id.startsWith('dt_thaydoi_')) score -= 350;
                    if (!headers.length && rows.length > 20) score -= 250;
                    if (!best || score > best.score) {
                        best = { score, headers };
                    }
                }
                const table = best && Array.isArray(best.headers) ? best : null;
                if (!table) return [];
                return table.headers;
            }"""
        )
        if isinstance(headers, list):
            return [lean_raw_value(h) for h in headers if lean_raw_value(h)]
    except Exception:
        pass
    return []


async def _is_queue_selector_table(scope: Any) -> bool:
    """Detect intermediate selector table with 'Há» tÃªn cÃ¡ nhÃ¢n/Ä‘Æ¡n vá»‹' + 'Chá»n'."""
    headers = await _read_table_headers(scope)
    if not headers:
        return False
    normalized = [_normalize_token(h) for h in headers if _normalize_token(h)]
    if not normalized:
        return False
    has_name_col = any(
        ("hoten" in h and ("canhan" in h or "donvi" in h or "donv")) or "hotencanhandonvi" in h
        for h in normalized
    )
    has_choose_col = any(h == "chon" or h.startswith("chon") for h in normalized)
    return has_name_col and has_choose_col and len(normalized) <= 6


async def _click_queue_selector_choose(scope: Any) -> str:
    """Click the best 'Chá»n' action inside the selector table."""
    try:
        info = await scope.evaluate(
            """() => {
                const normalize = (value) => String(value || '')
                    .normalize('NFD')
                    .replace(/[\\u0300-\\u036f]/g, '')
                    .toLowerCase()
                    .replace(/Ä‘/g, 'd')
                    .replace(/[^a-z0-9]+/g, '');
                const table =
                    document.querySelector('table.dataTable') ||
                    document.querySelector('table[id*="tbl"]') ||
                    document.querySelector('table[id*="grid"]') ||
                    document.querySelector('table');
                if (!table) return null;

                const headers = Array.from(table.querySelectorAll('thead th, thead td')).map((h) =>
                    normalize(h.innerText || h.textContent || '')
                );
                const chooseIdx = headers.findIndex((h) => h === 'chon' || h.startsWith('chon'));
                const rows = Array.from(table.querySelectorAll('tbody tr')).filter(
                    (row) => !row.querySelector('td.dataTables_empty')
                );
                let best = null;

                const pushCandidate = (row, el, rowIndex) => {
                    if (!el) return;
                    const visible = !!(el.offsetParent || el.getClientRects().length);
                    if (!visible) return;
                    const rowText = (row.innerText || row.textContent || '').trim();
                    const clickText = (el.innerText || el.textContent || el.value || '').trim();
                    const onclick = el.getAttribute('onclick') || '';
                    const href = el.getAttribute('href') || '';
                    const rowNorm = normalize(rowText);
                    const clickNorm = normalize(clickText);
                    let score = 0;
                    if (clickNorm.includes('chon')) score += 250;
                    if (rowNorm.includes('canhan') || rowNorm.includes('donvi')) score += 50;
                    if (/javascript:link\\(/i.test(href)) score += 90;
                    if (/showlist|link\\(/i.test(onclick + ' ' + href)) score += 60;
                    score += Math.max(0, 20 - Math.min(20, rowIndex));
                    if (!best || score > best.score) {
                        best = { score, rowText, clickText, onclick, href, el };
                    }
                };

                rows.forEach((row, rowIndex) => {
                    const cells = Array.from(row.querySelectorAll('td'));
                    if (chooseIdx >= 0 && chooseIdx < cells.length) {
                        for (const el of Array.from(
                            cells[chooseIdx].querySelectorAll(
                                'a,button,input[type=\"button\"],input[type=\"submit\"],[onclick]'
                            )
                        )) {
                            pushCandidate(row, el, rowIndex);
                        }
                    }
                    for (const el of Array.from(
                        row.querySelectorAll('a,button,input[type=\"button\"],input[type=\"submit\"],[onclick]')
                    )) {
                        pushCandidate(row, el, rowIndex);
                    }
                });

                if (!best || !best.el) return null;
                try {
                    best.el.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true }));
                } catch (e) {
                    try {
                        best.el.click();
                    } catch (e2) {}
                }
                return {
                    rowText: (best.rowText || '').slice(0, 180),
                    clickText: (best.clickText || '').slice(0, 80),
                    onclick: (best.onclick || '').slice(0, 180),
                    href: (best.href || '').slice(0, 180),
                };
            }"""
        )
    except Exception:
        info = None

    if not isinstance(info, dict):
        return ""
    click_text = lean_raw_value(info.get("clickText", ""))
    row_text = lean_raw_value(info.get("rowText", ""))
    if click_text and row_text:
        return f"{click_text} | {row_text}"
    if click_text:
        return click_text
    if row_text:
        return row_text
    return lean_raw_value(info.get("onclick", "")) or lean_raw_value(info.get("href", ""))


async def _table_data_row_count(scope: Any) -> int:
    try:
        count = await scope.evaluate(
            """() => {
                const normalize = (value) => String(value || '')
                    .normalize('NFD')
                    .replace(/[\\u0300-\\u036f]/g, '')
                    .toLowerCase()
                    .replace(/đ/g, 'd')
                    .replace(/[^a-z0-9]+/g, '');
                const tables = Array.from(document.querySelectorAll('table'));
                let best = null;
                for (const table of tables) {
                    const headers = Array.from(table.querySelectorAll('thead th, thead td'))
                        .map((h) => (h.innerText || h.textContent || '').trim())
                        .filter(Boolean);
                    const rows = Array.from(table.querySelectorAll('tbody tr')).filter(
                        (row) => !row.querySelector('td.dataTables_empty')
                    );
                    const headerNorm = headers.map(normalize);
                    const id = String(table.id || '').toLowerCase();
                    const cls = String(table.className || '').toLowerCase();
                    const visible = !!(table.offsetParent || table.getClientRects().length);
                    let score = 0;
                    if (visible) score += 200;
                    if (id === 'tabale_dsvb') score += 900;
                    if (id === 'dt_basic') score += 880;
                    if (table.closest('#div_data_list')) score += 700;
                    if (id === 'dt_basic') score += 500;
                    if (id.includes('dt_basic')) score += 450;
                    if (cls.includes('datatable')) score += 120;
                    if (rows.length) score += Math.min(150, rows.length);
                    if (rows.some((row) => row.getAttribute('flyid') || row.getAttribute('FlyID'))) score += 300;
                    if (rows.some((row) => row.getAttribute('tridrecord'))) score += 450;
                    if (headerNorm.some((h) => ['sodi', 'ngaybanhanh', 'kyhieu', 'trichyeu', 'tinhtrang'].includes(h))) score += 350;
                    if (headerNorm.some((h) => h.includes('tencanhandonvi') || h.includes('hotencanhandonvi'))) score += 180;
                    if (headerNorm.includes('vaitro')) score += 120;
                    if (headerNorm.includes('thutu')) score += 100;
                    if (headerNorm.includes('hanxuly')) score += 120;
                    if (headerNorm.includes('chon')) score += 40;
                    if (id === 'tbl_user_unit') score -= 180;
                    if (id === 'dt_ds_danhba') score -= 300;
                    if (id.startsWith('dt_thaydoi_')) score -= 350;
                    if (!headers.length && rows.length > 20) score -= 250;
                    if (!best || score > best.score) {
                        best = { score, rowCount: rows.length };
                    }
                }
                return best ? best.rowCount : 0;
            }"""
        )
        return int(count or 0)
    except Exception:
        return 0


async def _ensure_phase_queue_surface(
    page: Page,
    phase: dict,
    timeout_ms: int = 18000,
) -> bool:
    """
    If phase click lands on the selector table, click 'Chá»n' and wait for the
    actual outgoing-document table.
    """
    label = phase.get("label", phase.get("id", ""))
    scope = await _resolve_table_scope(page, timeout_ms=5000)
    if scope is None:
        return False
    if not await _is_queue_selector_table(scope):
        return True

    selector_rows = await _table_data_row_count(scope)
    if selector_rows == 0:
        logger.info("Phase [%s] selector table has 0 rows - waiting for final queue surface", label)
        settle_deadline = time.monotonic() + max(6.0, min(14.0, timeout_ms / 1000.0))
        while time.monotonic() < settle_deadline:
            try:
                await page.wait_for_load_state("domcontentloaded", timeout=1200)
            except Exception:
                pass
            next_scope = await _resolve_table_scope(page, timeout_ms=1200)
            if next_scope is None:
                await asyncio.sleep(0.3)
                continue
            if not await _is_queue_selector_table(next_scope):
                logger.info("Phase [%s] moved past selector to final surface", label)
                return True
            current_rows = await _table_data_row_count(next_scope)
            current_headers = await _read_table_headers(next_scope)
            normalized_headers = {_normalize_token(h) for h in current_headers if _normalize_token(h)}
            if (
                normalized_headers.intersection({"tencanhandonvi", "vaitro", "thutu", "hanxuly"})
                and "chon" not in normalized_headers
            ):
                logger.info("Phase [%s] resolved to account queue surface: %s", label, current_headers)
                return True
            if current_rows > 0:
                break
            await asyncio.sleep(0.45)
        logger.info("Phase [%s] selector stayed empty - treating as final empty surface", label)
        return True

    logger.info("Phase [%s] opened selector table â€” clicking 'Chá»n'", label)
    clicked_detail = await _click_queue_selector_choose(scope)
    if not clicked_detail:
        logger.warning("Phase [%s] selector table found but no clickable 'Chá»n' action", label)
        return False

    logger.info("Phase [%s] selector click: %s", label, clicked_detail)
    try:
        await page.wait_for_load_state("domcontentloaded", timeout=8000)
    except Exception:
        pass
    try:
        await page.wait_for_load_state("networkidle", timeout=6000)
    except Exception:
        pass

    deadline = time.monotonic() + max(2.0, timeout_ms / 1000.0)
    while time.monotonic() < deadline:
        next_scope = await _resolve_table_scope(page, timeout_ms=1600)
        if next_scope is None:
            await asyncio.sleep(0.25)
            continue
        if not await _is_queue_selector_table(next_scope):
            return True
        if await _table_data_row_count(next_scope) == 0:
            logger.info(
                "Phase [%s] selector table still active but has 0 rows â€” treating as empty phase",
                label,
            )
            return True
        await asyncio.sleep(0.35)

    logger.warning("Phase [%s] stayed on selector table after click", label)
    return False


async def _click_phase_menu_via_dom(
    page: Page,
    menu_texts: list[str],
    href_hints: Optional[list[str]] = None,
) -> str:
    """Best-effort DOM click for menu labels when get_by_text is unreliable."""
    tokens = [_normalize_token(x) for x in menu_texts]
    tokens = [x for x in tokens if x]
    hints = [lean_raw_value(x) for x in (href_hints or []) if lean_raw_value(x)]
    if not tokens and not hints:
        return ""
    for scope in _scope_candidates(page):
        try:
            clicked = await scope.evaluate(
                """(payload) => {
                    const needles = Array.isArray(payload?.needles) ? payload.needles : [];
                    const hrefHints = Array.isArray(payload?.hrefHints) ? payload.hrefHints : [];
                    const normalize = (value) => String(value || "")
                        .normalize("NFD")
                        .replace(/[\\u0300-\\u036f]/g, "")
                        .toLowerCase()
                        .replace(/Ä‘/g, "d")
                        .replace(/[^a-z0-9]+/g, "");
                    const hasNeedle = (text) => needles.some((n) => n && text.includes(n));
                    const hasHrefHint = (hrefLike) => {
                        const raw = String(hrefLike || "").toLowerCase();
                        return hrefHints.some((h) => h && raw.includes(String(h).toLowerCase()));
                    };
                    const scoreMatch = (text, clickText, href, onclick, tag) => {
                        let score = 0;
                        if (needles.some((n) => n && (text === n || clickText === n))) score += 250;
                        if (needles.some((n) => n && clickText.includes(n))) score += 180;
                        if (needles.some((n) => n && text.includes(n))) score += 120;
                        if (/javascript:link\\(/i.test(href || "")) score += 60;
                        if (/vanban_di|van_ban_di/i.test((href || "") + " " + (onclick || ""))) score += 90;
                        if (tag === "A" || tag === "BUTTON") score += 40;
                        score += Math.max(0, 35 - Math.min(35, text.length));
                        return score;
                    };

                    const nodes = Array.from(document.querySelectorAll("a,button,[role='button'],li,span,div"));
                    let best = null;
                    for (const node of nodes) {
                        const txtRaw = (node.innerText || node.textContent || "").trim();
                        const txt = normalize(txtRaw);
                        const clickable =
                            node.closest("a,button,[role='button']") ||
                            node.querySelector("a,button,[role='button']");
                        if (!clickable) continue;
                        const visible = !!(clickable.offsetParent || clickable.getClientRects().length);
                        const clickRaw = (clickable.innerText || clickable.textContent || "").trim();
                        const clickTxt = normalize(clickRaw);
                        const href = clickable.getAttribute("href") || "";
                        const onclick = clickable.getAttribute("onclick") || "";
                        const byText = (txt && hasNeedle(txt)) || (clickTxt && hasNeedle(clickTxt));
                        const byHref = hasHrefHint(href + " " + onclick);
                        if (!byText && !byHref) continue;
                        let score = scoreMatch(txt, clickTxt, href, onclick, clickable.tagName || "");
                        if (byHref) score += 260;
                        score += visible ? 20 : 5;
                        if (!best || score > best.score) {
                            best = {
                                score,
                                label: (clickRaw || txtRaw).slice(0, 120),
                                href: href.slice(0, 120),
                                onclick: onclick.slice(0, 120),
                                node: clickable,
                            };
                        }
                    }
                    if (!best || !best.node) return "";
                    const hrefRaw = best.node.getAttribute("href") || "";
                    const onclickRaw = best.node.getAttribute("onclick") || "";
                    if (/^javascript\\s*:/i.test(hrefRaw)) {
                        try {
                            // Hidden left-menu links in this portal often require direct JS execution.
                            const script = hrefRaw.replace(/^javascript\\s*:/i, "");
                            (0, eval)(script);
                        } catch (e) {}
                    } else if (onclickRaw) {
                        try {
                            (0, eval)(onclickRaw);
                        } catch (e) {}
                    }
                    try {
                        best.node.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true }));
                    } catch (e) {
                        try {
                            best.node.click();
                        } catch (e2) {}
                    }
                    return best.label || best.href || best.onclick || "";
                }""",
                {"needles": tokens, "hrefHints": hints},
            )
            clicked_label = lean_raw_value(clicked)
            if clicked_label:
                return clicked_label
        except Exception:
            continue
    return ""


async def _invoke_phase_menu_js_fallback(page: Page, phase: dict) -> str:
    """Execute known portal `link(...)` actions when menu elements are unavailable."""
    scripts = phase.get("menu_js_fallbacks", [])
    if not isinstance(scripts, list):
        return ""
    for script in scripts:
        raw_script = lean_raw_value(script)
        if not raw_script:
            continue
        for scope in _scope_candidates(page):
            try:
                ok = bool(
                    await scope.evaluate(
                        """(raw) => {
                            const source = String(raw || "").trim();
                            if (!source) return false;
                            const code = source.replace(/^javascript\\s*:/i, "");
                            try {
                                (0, eval)(code);
                                return true;
                            } catch (e) {
                                return false;
                            }
                        }""",
                        raw_script,
                    )
                )
            except Exception:
                ok = False
            if ok:
                return raw_script[:120]
    return ""


# ---------------------------------------------------------------------------
# Login
# ---------------------------------------------------------------------------

async def _login_form_visible(page: Page) -> bool:
    """Detect whether the portal is still on the login form."""
    try:
        return bool(
            await page.evaluate(
                """() => {
                    const visible = (node) =>
                        !!(node && (node.offsetParent || node.getClientRects().length));
                    const user = document.querySelector("#userName, #username, input[name='username'], input[name='userName']");
                    const pwd = document.querySelector("#passWord, #password, input[name='password'], input[type='password']");
                    if (visible(user) && visible(pwd)) return true;
                    const body = String(document.body ? (document.body.innerText || document.body.textContent || "") : "")
                        .toLowerCase();
                    return body.includes("tên truy cập") && body.includes("mật khẩu");
                }"""
            )
        )
    except Exception:
        return False


async def _login(page: Page, cfg: dict) -> bool:
    portal_cfg = cfg.get("stc_portal", {})
    url = portal_cfg.get("url", "https://qlvb.tphcm.gov.vn/qlvbdh/main")
    username = str(portal_cfg.get("username", "")).strip()
    password = str(portal_cfg.get("password", "")).strip()

    logger.info("Portal: %s", url)
    last_nav_error: Optional[Exception] = None
    for attempt in range(1, 4):
        try:
            await page.goto(url, wait_until="domcontentloaded", timeout=60000)
            last_nav_error = None
            break
        except Exception as exc:
            last_nav_error = exc
            logger.warning("Portal goto attempt %d failed: %s", attempt, exc)
            if attempt >= 3:
                raise
            await asyncio.sleep(min(5 * attempt, 12))
    if last_nav_error:
        raise last_nav_error

    if username and password:
        try:
            for sel in [
                "#userName",
                "#username",
                "input[name='username']",
                "input[name='userName']",
                "input[type='text']:visible",
            ]:
                try:
                    await page.fill(sel, username, timeout=3000)
                    break
                except Exception:
                    pass
            for sel in [
                "#passWord",
                "#password",
                "input[name='password']",
                "input[type='password']:visible",
            ]:
                try:
                    await page.fill(sel, password, timeout=3000)
                    break
                except Exception:
                    pass
            for sel in [
                "#submitBtn",
                "input[type='submit']#submitBtn",
                "button[type='submit']",
                "input[type='submit']",
                ".btn-login",
                ".login-btn",
            ]:
                try:
                    await page.click(sel, timeout=3000)
                    break
                except Exception:
                    pass
            await page.wait_for_load_state("networkidle", timeout=20000)
        except Exception as exc:
            logger.warning("Auto-login error: %s - waiting for manual login", exc)

    # Wait for logged-in state (max 5 min)
    deadline = time.monotonic() + 300
    while time.monotonic() < deadline:
        if not await _login_form_visible(page):
            logger.info("Logged in. URL: %s", page.url[:80])
            return True
        await asyncio.sleep(3)

    logger.error("Login timeout")
    return False


async def _open_portal_page(ctx: Any, cfg: dict) -> Page:
    page = await ctx.new_page()
    page.on("dialog", lambda dialog: asyncio.create_task(_safe_dismiss_dialog(dialog)))
    await _block_noise(page)
    if not await _login(page, cfg):
        await page.close()
        raise RuntimeError("Portal login failed")
    return page


# ---------------------------------------------------------------------------
# Phase navigation
# ---------------------------------------------------------------------------

async def _navigate_phase(page: Page, phase: dict) -> bool:
    """Navigate to a specific VB Äi section by trying menu text matches."""
    label = phase["label"]
    menu_texts = phase["menu_texts"]
    url_signal = phase["url_signal"]

    logger.info("Navigating to phase: %s", label)

    # First try deterministic portal runtime actions.
    clicked = False
    for _ in range(3):
        js_fallback = await _invoke_phase_menu_js_fallback(page, phase)
        if js_fallback:
            logger.info("Clicked menu via JS fallback: %s", js_fallback)
            clicked = True
            try:
                await page.wait_for_load_state("domcontentloaded", timeout=10000)
            except Exception:
                pass
            break
        await asyncio.sleep(0.6)

    if not clicked:
        # Try each menu text variant across page + frames.
        for text in menu_texts:
            for scope in _scope_candidates(page):
                try:
                    el = scope.get_by_text(text, exact=False).first
                    if await el.is_visible(timeout=1800):
                        await el.click()
                        await asyncio.sleep(1.2)
                        await page.wait_for_load_state("domcontentloaded", timeout=10000)
                        logger.debug("Clicked menu text: %r", text)
                        clicked = True
                        break
                except Exception:
                    continue
            if clicked:
                break

    if not clicked:
        for _ in range(4):
            dom_click_label = await _click_phase_menu_via_dom(
                page,
                menu_texts,
                phase.get("href_hints", []),
            )
            if dom_click_label:
                logger.info("Clicked menu via DOM fallback: %s", dom_click_label)
                clicked = True
                try:
                    await page.wait_for_load_state("domcontentloaded", timeout=8000)
                except Exception:
                    pass
                break
            await asyncio.sleep(0.8)

    if not clicked:
        logger.warning("Could not find/click phase menu for [%s]", label)
        return False

    await asyncio.sleep(1)

    # Verify by URL or table presence
    current_url = page.url.lower()
    url_hints = [lean_raw_value(h).lower() for h in phase.get("href_hints", []) if lean_raw_value(h)]
    if any(hint in current_url for hint in url_hints):
        logger.info("Phase hinted by URL token: %s", page.url[:80])
        if (await _wait_table_any(page, timeout_ms=25000)) is None:
            if await _resolve_table_scope(page, timeout_ms=5000) is None:
                return False
        if not await _ensure_phase_queue_surface(page, phase, timeout_ms=22000):
            return False
        return await _ensure_vbdi_result_list(page, phase, timeout_ms=24000)

    if url_signal in current_url:
        logger.info("Phase confirmed by URL: %s", page.url[:80])
        if (await _wait_table_any(page, timeout_ms=15000)) is None:
            return False
        if not await _ensure_phase_queue_surface(page, phase, timeout_ms=15000):
            return False
        return await _ensure_vbdi_result_list(page, phase, timeout_ms=22000)

    # Table present in page/frame is good enough
    if (await _wait_table_any(page, timeout_ms=25000)) is not None:
        if await _ensure_phase_queue_surface(page, phase, timeout_ms=12000):
            if await _ensure_vbdi_result_list(page, phase, timeout_ms=22000):
                logger.info("Phase table visible (URL signal '%s' not in URL)", url_signal)
                return True

    logger.warning("Phase navigation uncertain. URL: %s", page.url[:80])
    return False


# ---------------------------------------------------------------------------
# Auto-detect table columns
# ---------------------------------------------------------------------------

async def _detect_columns(scope: Any) -> list[str]:
    """Extract all <th> header texts from the DataTable."""
    try:
        headers = await scope.evaluate("""
            () => {
                const isVisible = (node) => !!(node && (node.offsetParent || node.getClientRects().length));
                const normalize = (value) => String(value || '')
                    .normalize('NFD')
                    .replace(/[\\u0300-\\u036f]/g, '')
                    .toLowerCase()
                    .replace(/đ/g, 'd')
                    .replace(/[^a-z0-9]+/g, '');
                const tables = Array.from(document.querySelectorAll('table'));
                let best = null;
                for (const t of tables) {
                    const headers = Array.from(t.querySelectorAll('thead th, thead td'))
                        .filter((h) => isVisible(h) && (h.innerText || h.textContent || '').trim())
                        .map((h) => (h.innerText || h.textContent || '').trim());
                    const rows = Array.from(t.querySelectorAll('tbody tr')).filter(
                        (row) => !row.querySelector('td.dataTables_empty')
                    );
                    const headerNorm = headers.map(normalize);
                    const id = String(t.id || '').toLowerCase();
                    const cls = String(t.className || '').toLowerCase();
                    const visible = !!(t.offsetParent || t.getClientRects().length);
                    let score = 0;
                    if (visible) score += 200;
                    if (id === 'tabale_dsvb') score += 900;
                    if (id === 'dt_basic') score += 880;
                    if (t.closest('#div_data_list')) score += 700;
                    if (id === 'dt_basic') score += 500;
                    if (id.includes('dt_basic')) score += 450;
                    if (cls.includes('datatable')) score += 120;
                    if (rows.length) score += Math.min(150, rows.length);
                    if (rows.some((row) => row.getAttribute('flyid') || row.getAttribute('FlyID'))) score += 300;
                    if (rows.some((row) => row.getAttribute('tridrecord'))) score += 450;
                    if (headerNorm.some((h) => ['sodi', 'ngaybanhanh', 'kyhieu', 'trichyeu', 'tinhtrang'].includes(h))) score += 350;
                    if (headerNorm.some((h) => h.includes('tencanhandonvi') || h.includes('hotencanhandonvi'))) score += 180;
                    if (headerNorm.includes('vaitro')) score += 120;
                    if (headerNorm.includes('thutu')) score += 100;
                    if (headerNorm.includes('hanxuly')) score += 120;
                    if (headerNorm.includes('chon')) score += 40;
                    if (id === 'tbl_user_unit') score -= 180;
                    if (id === 'dt_ds_danhba') score -= 300;
                    if (id.startsWith('dt_thaydoi_')) score -= 350;
                    if (!headers.length && rows.length > 20) score -= 250;
                    if (!best || score > best.score) {
                        best = { score, headers };
                    }
                }
                if (best && best.headers && best.headers.length) return best.headers;
                return [];
            }
        """)
        if headers:
            logger.info("Detected %d columns: %s", len(headers), headers)
            return [h for h in headers if h]
    except Exception as exc:
        logger.warning("Column detection failed: %s", exc)
    return []


def _normalize_header(raw: str) -> str:
    """Apply _HEADER_RENAMES, fallback to stripped raw text."""
    stripped = raw.strip()
    return _HEADER_RENAMES.get(stripped, stripped)


def _build_column_list(detected_raw: list[str]) -> list[str]:
    """Build the live-export columns from the visible portal header order."""
    normalized = [_normalize_header(h) for h in detected_raw if h.strip()]
    seen = set()
    cols: list[str] = []
    if "STT" not in seen:
        cols.append("STT")
        seen.add("STT")
    for c in normalized:
        if c not in seen and c not in ("STT", ""):
            cols.append(c)
            seen.add(c)
    for c in _TAIL_COLUMNS:
        if c not in seen:
            cols.append(c)
            seen.add(c)
    return cols


def _phase_resume_enabled(cfg: dict) -> bool:
    """Only resume completed phase checkpoints when explicitly requested."""
    return bool(cfg.get("scrape", {}).get("resume_checkpoint", False))


# ---------------------------------------------------------------------------
# Row extraction
# ---------------------------------------------------------------------------

async def _extract_rows_js(scope: Any, detected_headers: list[str]) -> list[dict]:
    """Extract all visible rows from DataTable via JS. Returns list of dicts."""
    try:
        raw_rows = await scope.evaluate("""
            () => {
                const isVisible = (node) => !!(node && (node.offsetParent || node.getClientRects().length));
                const normalize = (value) => String(value || '')
                    .normalize('NFD')
                    .replace(/[\\u0300-\\u036f]/g, '')
                    .toLowerCase()
                    .replace(/đ/g, 'd')
                    .replace(/[^a-z0-9]+/g, '');
                const tables = Array.from(document.querySelectorAll('table'));
                let best = null;
                for (const t of tables) {
                    const visibleHeaderCells = Array.from(t.querySelectorAll('thead th, thead td'))
                        .filter((h) => isVisible(h));
                    const keptHeaderIndexes = [];
                    const headers = [];
                    visibleHeaderCells.forEach((h, idx) => {
                        const text = (h.innerText || h.textContent || '').trim();
                        if (isVisible(h) && text) {
                            keptHeaderIndexes.push(idx);
                            headers.push(text);
                        }
                    });
                    const rows = Array.from(t.querySelectorAll('tbody tr')).filter(
                        (tr) => !tr.querySelector('td.dataTables_empty')
                    );
                    const headerNorm = headers.map(normalize);
                    const id = String(t.id || '').toLowerCase();
                    const cls = String(t.className || '').toLowerCase();
                    const visible = !!(t.offsetParent || t.getClientRects().length);
                    let score = 0;
                    if (visible) score += 200;
                    if (id === 'tabale_dsvb') score += 900;
                    if (id === 'dt_basic') score += 880;
                    if (t.closest('#div_data_list')) score += 700;
                    if (id === 'dt_basic') score += 500;
                    if (id.includes('dt_basic')) score += 450;
                    if (cls.includes('datatable')) score += 120;
                    if (rows.length) score += Math.min(150, rows.length);
                    if (rows.some((row) => row.getAttribute('flyid') || row.getAttribute('FlyID'))) score += 300;
                    if (rows.some((row) => row.getAttribute('tridrecord'))) score += 450;
                    if (headerNorm.some((h) => ['sodi', 'ngaybanhanh', 'kyhieu', 'trichyeu', 'tinhtrang'].includes(h))) score += 350;
                    if (headerNorm.some((h) => h.includes('tencanhandonvi') || h.includes('hotencanhandonvi'))) score += 180;
                    if (headerNorm.includes('vaitro')) score += 120;
                    if (headerNorm.includes('thutu')) score += 100;
                    if (headerNorm.includes('hanxuly')) score += 120;
                    if (headerNorm.includes('chon')) score += 40;
                    if (id === 'tbl_user_unit') score -= 180;
                    if (id === 'dt_ds_danhba') score -= 300;
                    if (id.startsWith('dt_thaydoi_')) score -= 350;
                    if (!headers.length && rows.length > 20) score -= 250;
                    if (!best || score > best.score) {
                        best = { score, headers, rows, keptHeaderIndexes };
                    }
                }
                if (!best || !Array.isArray(best.rows) || !best.rows.length) {
                    return [];
                }
                const out = [];
                for (const tr of best.rows) {
                    const rawCells = Array.from(tr.querySelectorAll('td'));
                    const visibleCells = rawCells.filter((td) => isVisible(td));
                    let rowCells = visibleCells.length ? visibleCells : rawCells;
                    let cells = best.keptHeaderIndexes.map((idx) => {
                        const td = rowCells[idx];
                        return td ? (td.innerText || td.textContent || '').trim() : '';
                    });
                    if (!cells.length || cells.every((c) => !c)) {
                        rowCells = rawCells;
                        cells = best.keptHeaderIndexes.map((idx) => {
                            const td = rowCells[idx];
                            return td ? (td.innerText || td.textContent || '').trim() : '';
                        });
                    }
                    if ((!cells.length || cells.every((c) => !c)) && rawCells.length) {
                        cells = rawCells.map((td) => (td.innerText || td.textContent || '').trim());
                    }
                    if (!cells.length || cells.every((c) => !c)) continue;
                    const obj = {};
                    best.headers.forEach((h, i) => { obj[h] = cells[i] || ''; });
                    out.push(obj);
                }
                return out;
            }
        """)
        if not raw_rows:
            return []

        result = []
        for raw in raw_rows:
            row: dict = {}
            for k, v in raw.items():
                col = _normalize_header(k)
                row[col] = lean_raw_value(str(v) if v else "")
            result.append(row)
        return result

    except Exception as exc:
        logger.warning("JS row extraction failed: %s", exc)
        return []


# ---------------------------------------------------------------------------
# Pagination
# ---------------------------------------------------------------------------

async def _set_page_size(scope: Any, size: int = 50) -> None:
    state = await _vbdi_list_state(scope)
    if state.get("hasHost"):
        try:
            before_rows = int(state.get("rowCount") or 0)
            changed = lean_raw_value(await scope.evaluate(
                """(pageSize) => {
                    const isVisible = (node) => !!(node && (node.offsetParent || node.getClientRects().length));
                    const candidates = Array.from(document.querySelectorAll(
                        '#div_data_list select, #dt_basic_wrapper select, .dataTables_length select, select'
                    )).filter((sel) => {
                        const meta = `${sel.id || ''} ${sel.name || ''} ${sel.className || ''}`.toLowerCase();
                        return isVisible(sel)
                            && /pagerec|_length|datatable/.test(meta)
                            && Array.from(sel.options || []).some((opt) => String(opt.value || '') === String(pageSize));
                    });
                    const sel = candidates.find((node) => node.id === 'selectPageRec')
                        || candidates.find((node) => node.closest('#div_data_list, #dt_basic_wrapper'))
                        || candidates[0];
                    if (!sel) return false;
                    sel.value = String(pageSize);
                    if (window.page) window.page.page_rec = parseInt(pageSize, 10) || window.page.page_rec;
                    try {
                        sel.dispatchEvent(new Event('change', { bubbles: true }));
                    } catch (e) {}
                    try {
                        if (typeof window.vbdi_quickSearch === 'function') {
                            window.vbdi_quickSearch(true);
                            return 'vbdi_quickSearch';
                        }
                    } catch (e) {}
                    try {
                        if (typeof window.getListPaging === 'function' && typeof window.typeget !== 'undefined') {
                            window.getListPaging(window.typeget, 1);
                            return 'getListPaging';
                        }
                    } catch (e) {}
                    return 'change-only';
                }""",
                size,
            ))
            if changed:
                deadline = time.monotonic() + 8.0
                while time.monotonic() < deadline:
                    probe = await _vbdi_list_state(scope)
                    try:
                        probe_rows = int(probe.get("rowCount") or 0)
                        probe_page_rec = int(probe.get("pageRec") or 0)
                    except Exception:
                        probe_rows = 0
                        probe_page_rec = 0
                    if probe_rows > before_rows or probe_page_rec == size:
                        try:
                            await _wait_table(scope, timeout_ms=3000)
                        except Exception:
                            pass
                        break
                    await asyncio.sleep(0.35)
                return
        except Exception:
            pass
    try:
        sel = scope.locator(_SEL["rows_select"]).first
        if await sel.is_visible(timeout=2000):
            await sel.select_option(str(size))
            await _wait_table(scope)
    except Exception:
        pass


async def _get_page_count(scope: Any) -> int:
    """Estimate total pages from DataTables info text."""
    state = await _vbdi_list_state(scope)
    try:
        total_pages = int(state.get("totalPages") or 0)
    except Exception:
        total_pages = 0
    if total_pages > 0:
        return total_pages
    try:
        info = await scope.locator(_SEL["page_info"]).text_content(timeout=3000)
        # "Hiá»ƒn thá»‹ 1 Ä‘áº¿n 50 trong tá»•ng sá»‘ 234 báº£n ghi" or "Showing 1 to 50 of 234 entries"
        m = re.search(r"(\d[\d.,]*)\s*(?:báº£n ghi|entries|dÃ²ng|records)", info or "", re.I)
        if m:
            total = int(re.sub(r"[.,]", "", m.group(1)))
            return max(1, -(-total // 50))
    except Exception:
        pass
    return 999  # unknown â€” will stop when no next button


async def _next_page(scope: Any) -> bool:
    state = await _vbdi_list_state(scope)
    try:
        current_page = int(state.get("currentPage") or 0)
        total_pages = int(state.get("totalPages") or 0)
        total_rec = int(state.get("totalRec") or 0)
        row_count = int(state.get("rowCount") or 0)
        current_page_dom = int(state.get("currentPageDom") or 0)
        total_pages_dom = int(state.get("totalPagesDom") or 0)
    except Exception:
        current_page = 0
        total_pages = 0
        total_rec = 0
        row_count = 0
        current_page_dom = 0
        total_pages_dom = 0
    current_page = max(current_page, current_page_dom)
    total_pages = max(total_pages, total_pages_dom)
    if state.get("hasHost"):
        estimated_pages = total_pages
        if total_rec > 0 and row_count > 0:
            estimated_pages = max(estimated_pages, -(-total_rec // row_count))
        if current_page <= 0 and row_count > 0 and estimated_pages > 1:
            current_page = 1
        if current_page > 0 and estimated_pages > 0 and current_page < estimated_pages:
            try:
                before_key = lean_raw_value(state.get("firstRowKey", ""))
                next_page = current_page + 1
                ok = await scope.evaluate(
                    """(pageNum) => {
                        try {
                            if (typeof window.getListPaging === 'function' && typeof window.typeget !== 'undefined') {
                                window.getListPaging(window.typeget, pageNum);
                                return true;
                            }
                        } catch (e) {}
                        return false;
                    }""",
                    next_page,
                )
                if ok:
                    deadline = time.monotonic() + 12.0
                    while time.monotonic() < deadline:
                        probe = await _vbdi_list_state(scope)
                        try:
                            probe_page = int(probe.get("currentPage") or 0)
                        except Exception:
                            probe_page = 0
                        probe_key = lean_raw_value(probe.get("firstRowKey", ""))
                        if probe_key and probe_key != before_key:
                            try:
                                await _wait_table(scope, timeout_ms=3000)
                            except Exception:
                                pass
                            return True
                        if probe_page == next_page:
                            try:
                                await _wait_table(scope, timeout_ms=3000)
                            except Exception:
                                pass
                            settle_deadline = time.monotonic() + 4.0
                            while time.monotonic() < settle_deadline:
                                settled = await _vbdi_list_state(scope)
                                settled_key = lean_raw_value(settled.get("firstRowKey", ""))
                                if not before_key or (settled_key and settled_key != before_key):
                                    return True
                                await asyncio.sleep(0.3)
                            break
                        await asyncio.sleep(0.4)
            except Exception:
                pass
            try:
                before_key = lean_raw_value(state.get("firstRowKey", ""))
                clicked = await scope.evaluate(
                    """(pageNum) => {
                        const candidates = Array.from(document.querySelectorAll(
                            '.paginate_button, .pagination li a, .pagination li span'
                        ));
                        const target = candidates.find((node) => String(node.innerText || node.textContent || '').trim() === String(pageNum));
                        if (!target) return false;
                        try {
                            target.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, view: window }));
                            return true;
                        } catch (e) {}
                        try {
                            target.click();
                            return true;
                        } catch (e) {}
                        return false;
                    }""",
                    next_page,
                )
                if clicked:
                    deadline = time.monotonic() + 10.0
                    while time.monotonic() < deadline:
                        probe = await _vbdi_list_state(scope)
                        try:
                            probe_page = max(
                                int(probe.get("currentPage") or 0),
                                int(probe.get("currentPageDom") or 0),
                            )
                        except Exception:
                            probe_page = 0
                        probe_key = lean_raw_value(probe.get("firstRowKey", ""))
                        if probe_page == next_page or (probe_key and probe_key != before_key):
                            try:
                                await _wait_table(scope, timeout_ms=3000)
                            except Exception:
                                pass
                            return True
                        await asyncio.sleep(0.35)
            except Exception:
                pass
    for selector in [
        _SEL["next_btn"],
        "#dataTables_next:not(.disabled)",
        "a#dataTables_next:not(.disabled)",
        "li#dataTables_next:not(.disabled) a",
    ]:
        try:
            before_state = await _vbdi_list_state(scope)
            before_page = max(
                int(before_state.get("currentPage") or 0),
                int(before_state.get("currentPageDom") or 0),
            )
            before_key = lean_raw_value(before_state.get("firstRowKey", ""))
            btn = scope.locator(selector).first
            if not await btn.is_visible(timeout=1500):
                continue
            cls = (await btn.get_attribute("class") or "").lower()
            aria_disabled = (await btn.get_attribute("aria-disabled") or "").lower()
            if "disabled" in cls or aria_disabled == "true":
                continue
            await btn.click()
            deadline = time.monotonic() + 10.0
            while time.monotonic() < deadline:
                probe = await _vbdi_list_state(scope)
                try:
                    probe_page = max(
                        int(probe.get("currentPage") or 0),
                        int(probe.get("currentPageDom") or 0),
                    )
                except Exception:
                    probe_page = 0
                probe_key = lean_raw_value(probe.get("firstRowKey", ""))
                if (probe_page and probe_page != before_page) or (probe_key and probe_key != before_key):
                    try:
                        await _wait_table(scope, timeout_ms=3000)
                    except Exception:
                        pass
                    return True
                await asyncio.sleep(0.35)
        except Exception:
            continue
    return False


# ---------------------------------------------------------------------------
# Phase scrape
# ---------------------------------------------------------------------------

async def _scrape_phase(
    page: Page,
    phase: dict,
    cfg: dict,
    checkpoint: dict,
) -> tuple[list[dict], list[str]]:
    """
    Scrape all pages of one phase section.
    Returns (rows, column_list).
    column_list = auto-detected + normalized, used for Excel output.
    """
    phase_id = phase["id"]
    label    = phase["label"]
    suffix   = phase["record_suffix"]
    scrape_cfg = cfg.get("scrape", {})
    max_pages = scrape_cfg.get("max_pages", 0)
    rows_per_page = int(scrape_cfg.get("rows_per_page", 50) or 50)
    dedupe_phase = phase.get("flow_role") != "official_append"
    phase_c_cutoff, phase_c_n_days = (None, 0)
    if phase_id == "da_xu_ly":
        phase_c_cutoff, phase_c_n_days = _phase_c_cutoff_date(cfg)

    # Resume state
    phase_cp = checkpoint.setdefault("phases", {}).setdefault(phase_id, {})
    done_keys: set = set(phase_cp.get("processed_ids", []))
    start_page = phase_cp.get("last_page", 1)

    logger.info("Phase [%s] start (resume_page=%d, done_so_far=%d)",
                label, start_page, len(done_keys))

    await _ensure_vbdi_result_list(page, phase, timeout_ms=12000)
    scope = await _resolve_table_scope(page, timeout_ms=9000)
    if scope is None:
        logger.warning("Phase [%s] could not resolve DataTable scope", label)
        return [], _build_column_list([])

    await _set_page_size(scope, rows_per_page)

    # Detect columns on first page
    detected_raw = await _detect_columns(scope)
    col_list = _build_column_list(detected_raw)
    logger.info("Phase [%s] columns (%d): %s", label, len(col_list), col_list)

    # If resuming mid-run, fast-forward pages (re-scrape them to rebuild state)
    all_rows: list[dict] = list(phase_cp.get("rows_so_far", []))
    page_num = 1

    # Fast-forward to start_page
    if start_page > 1:
        logger.info("Phase [%s] fast-forwarding to page %d...", label, start_page)
        while page_num < start_page:
            if not await _next_page(scope):
                break
            page_num += 1

    while True:
        logger.info("  [%s] page %d...", label, page_num)
        rows = await _extract_rows_js(scope, detected_raw)

        if not rows:
            # Check for "no data" indicator
            try:
                no_data = scope.locator(_SEL["no_data"]).first
                if await no_data.is_visible(timeout=2000):
                    logger.info("  [%s] no data â€” section empty", label)
                    break
            except Exception:
                pass
            logger.info("  [%s] zero rows extracted â€” stopping", label)
            break

        if phase_id == "da_xu_ly" and phase_c_cutoff is not None:
            filtered_rows: list[dict] = []
            parsed_dates: list[date] = []
            for r in rows:
                if not _has_meaningful_summary(r):
                    continue
                d = _phase_c_row_release_date(r)
                if d is not None:
                    parsed_dates.append(d)
                if d is None or d >= phase_c_cutoff:
                    filtered_rows.append(r)
            rows = filtered_rows
            if not rows:
                logger.info(
                    "  [%s] page %d: no rows with summary remain within cutoff %s (N=%d) â€” stopping",
                    label,
                    page_num,
                    phase_c_cutoff.isoformat(),
                    phase_c_n_days,
                )
                break
            # Heuristic early stop: if list seems sorted by release date desc and last date is older than cutoff.
            if len(parsed_dates) >= 4:
                sorted_desc = all(parsed_dates[i] >= parsed_dates[i + 1] for i in range(len(parsed_dates) - 1))
                last_date = parsed_dates[-1]
                if sorted_desc and last_date < phase_c_cutoff:
                    logger.info(
                        "  [%s] page %d: reached cutoff %s (N=%d) â€” stopping pagination",
                        label,
                        page_num,
                        phase_c_cutoff.isoformat(),
                        phase_c_n_days,
                    )
                    # Add this page's kept rows, then stop after checkpoint save.
                    stop_after_page = True
                else:
                    stop_after_page = False
            else:
                stop_after_page = False
        else:
            if phase_id == "da_xu_ly":
                rows = [r for r in rows if _has_meaningful_summary(r)]
                if not rows:
                    logger.info("  [%s] page %d: all rows missing summary â€” stopping", label, page_num)
                    break
            stop_after_page = False

        new_in_page = 0
        for i, row in enumerate(rows):
            row["STT"]     = len(all_rows) + 1
            row["Nguồn"]   = label
            row["tracelog"] = f"phase={phase_id} page={page_num} row={i+1}"
            row["Record ID"] = _build_record_id(
                row.get("Ngày ban hành", ""),
                len(all_rows) + 1,
                suffix,
            )
            skip_k = _skip_key(row)
            if dedupe_phase and skip_k and skip_k in done_keys:
                continue
            all_rows.append(row)
            if dedupe_phase and skip_k:
                done_keys.add(skip_k)
            new_in_page += 1

        logger.info("  [%s] page %d: +%d new rows (total %d)",
                    label, page_num, new_in_page, len(all_rows))

        # Save checkpoint after each page
        phase_cp["processed_ids"] = list(done_keys) if dedupe_phase else []
        phase_cp["last_page"]     = page_num
        phase_cp["rows_so_far"]   = all_rows[-500:]  # keep last 500 to avoid huge checkpoints
        save_checkpoint(
            os.path.join(_layout_dirs()[0], _CHECKPOINT_FILE),
            checkpoint,
        )

        if max_pages and page_num >= max_pages:
            logger.info("  [%s] max_pages=%d reached", label, max_pages)
            break

        if stop_after_page:
            break

        if not await _next_page(scope):
            logger.info("  [%s] last page at %d", label, page_num)
            break
        page_num += 1

    # Mark phase complete
    phase_cp["done"]          = True
    phase_cp["total_rows"]    = len(all_rows)
    phase_cp["last_page"]     = page_num
    logger.info("Phase [%s] complete: %d total rows", label, len(all_rows))
    return all_rows, col_list


# ---------------------------------------------------------------------------
# Record ID + skip key
# ---------------------------------------------------------------------------

def _build_record_id(date_str: str, ordinal: int, suffix: str) -> str:
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%y"):
        try:
            dt = datetime.strptime(date_str.strip(), fmt)
            return f"{dt.strftime('%y')}.{dt.month}.{dt.day:02d}.{ordinal:03d}.{_RECORD_ID_PREFIX}_{suffix}"
        except ValueError:
            pass
    now = datetime.now()
    return f"{now.strftime('%y')}.{now.month}.{now.day:02d}.{ordinal:03d}.{_RECORD_ID_PREFIX}_{suffix}"


def _skip_key(row: dict) -> str:
    so_di  = lean_raw_value(row.get("Số đi", ""))
    ky_hieu = lean_raw_value(row.get("Ký hiệu", ""))
    ngay   = lean_raw_value(row.get("Ngày ban hành", ""))
    if so_di or ky_hieu:
        return f"{so_di}|{ky_hieu}|{ngay}"
    return ""


def _append_trace(existing: object, note: str) -> str:
    """Append one compact audit note without dropping previous scrape trace."""
    current = lean_raw_value(existing)
    note = lean_raw_value(note)
    if not note:
        return current
    if not current:
        return note
    if note in current:
        return current
    return f"{current}; {note}"


def _migrate_record_id_suffix(value: object, old_suffix: str, new_suffix: str) -> str:
    text = lean_raw_value(value)
    if not text:
        return ""
    old_token = f"{_RECORD_ID_PREFIX}_{old_suffix}"
    new_token = f"{_RECORD_ID_PREFIX}_{new_suffix}"
    return text.replace(old_token, new_token)


def _migrate_phase_record_ids(rows: list[dict], old_suffix: str, new_suffix: str) -> list[dict]:
    migrated: list[dict] = []
    for row in rows:
        current = deepcopy(row)
        record_id = _migrate_record_id_suffix(current.get("Record ID", ""), old_suffix, new_suffix)
        if record_id:
            current["Record ID"] = record_id
        migrated.append(current)
    return migrated


def _migrate_checkpoint_record_ids(checkpoint: dict) -> bool:
    """
    One-way migration for historical issued rows after changing the can_phat_hanh
    suffix from CPH to DPH.
    """
    phases = checkpoint.get("phases", {}) if isinstance(checkpoint, dict) else {}
    phase_cp = phases.get("can_phat_hanh")
    if not isinstance(phase_cp, dict):
        return False
    rows = phase_cp.get("rows_so_far", [])
    if not rows:
        return False
    migrated_rows = _migrate_phase_record_ids(rows, "CPH", "DPH")
    changed = migrated_rows != rows
    if changed:
        phase_cp["rows_so_far"] = migrated_rows
    return changed


def _coerce_int(value: object, default: int = 0) -> int:
    try:
        return int(str(value).strip())
    except Exception:
        return default


def _parse_vn_date(value: object) -> Optional[date]:
    """
    Parse common portal date formats (Vietnam dd/mm/yyyy).
    Returns a date or None if unparsable.
    """
    raw = lean_raw_value(value)
    if not raw:
        return None
    raw = raw.strip()
    # Remove time portion if present: "dd/mm/yyyy hh:mm"
    raw = re.split(r"\s+", raw, maxsplit=1)[0].strip()
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%y", "%d-%m-%y"):
        try:
            return datetime.strptime(raw, fmt).date()
        except Exception:
            continue
    m = re.search(r"(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})", raw)
    if not m:
        return None
    try:
        d = int(m.group(1))
        mo = int(m.group(2))
        y = int(m.group(3))
        if y < 100:
            y += 2000
        return date(y, mo, d)
    except Exception:
        return None


def _normalize_dedupe_text(value: object) -> str:
    text = lean_raw_value(value).strip().lower()
    if not text:
        return ""
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.replace("đ", "d")
    text = re.sub(r"\s+", " ", text)
    return text


def _dedupe_phase_c_rows(rows: list[dict], phase: dict) -> list[dict]:
    """
    Phase C appends rows every run, but if rows match on all 4 normalized
    business fields below, keep one and append tracelog:
    - Ký hiệu
    - Trích yếu
    - Hình thức
    - Người soạn thảo
    """
    phase_code = phase.get("phase_code", phase.get("id", ""))
    kept: dict[str, dict] = {}
    passthrough: list[dict] = []

    for row in rows:
        current = deepcopy(row)
        ky_hieu = _normalize_dedupe_text(current.get("Ký hiệu", ""))
        trich_yeu = _normalize_dedupe_text(current.get("Trích yếu", ""))
        hinh_thuc = _normalize_dedupe_text(current.get("Hình thức", ""))
        nguoi_soan_thao = _normalize_dedupe_text(current.get("Người soạn thảo", ""))
        if not (ky_hieu and trich_yeu and hinh_thuc and nguoi_soan_thao):
            passthrough.append(current)
            continue
        key = f"{ky_hieu}|{trich_yeu}|{hinh_thuc}|{nguoi_soan_thao}"
        prev = kept.get(key)
        if prev is None:
            kept[key] = current
            continue
        prev["tracelog"] = _append_trace(
            prev.get("tracelog", ""),
            f"flow={phase_code}:append_duplicate_matched_row_trace="
            + lean_raw_value(current.get("tracelog", "")),
        )
        kept[key] = prev

    return passthrough + list(kept.values())


def _phase_c_cutoff_date(cfg: dict) -> tuple[Optional[date], int]:
    """
    Returns (cutoff_date, n_days). cutoff_date None means no filtering.
    N=0 => no filtering.
    """
    scrape_cfg = cfg.get("scrape", {}) if isinstance(cfg, dict) else {}
    n_days = _coerce_int(scrape_cfg.get("date_scope_days", 15), default=15)
    if n_days <= 0:
        return None, 0
    cutoff = datetime.now().date() - timedelta(days=n_days)
    return cutoff, n_days


def _phase_c_row_release_date(row: dict) -> Optional[date]:
    return _parse_vn_date(row.get("Ngày phát hành", "")) or _parse_vn_date(row.get("Ngày ban hành", ""))


def _has_meaningful_summary(row: dict) -> bool:
    return bool(lean_raw_value(row.get("Trích yếu", "")))


def _phase_result_needs_retry(phase: dict, rows: list[dict]) -> bool:
    phase_id = lean_raw_value(phase.get("id", ""))
    row_count = len(rows)
    if phase_id == "can_xu_ly":
        return row_count == 0
    if phase_id in {"can_phat_hanh", "da_xu_ly"}:
        return 0 < row_count < 20
    return False


def _latest_rows_by_document(rows: list[dict], phase: dict) -> list[dict]:
    """
    A/B are draft queues. Keep only the latest scraped row for each document key.
    Earlier duplicate draft observations are represented in the kept row's tracelog.
    """
    latest: dict[str, dict] = {}
    passthrough: list[dict] = []
    phase_code = phase.get("phase_code", phase.get("id", ""))

    for row in rows:
        key = _skip_key(row)
        if not key:
            passthrough.append(row)
            continue

        current = deepcopy(row)
        current["tracelog"] = _append_trace(
            current.get("tracelog", ""),
            f"flow={phase_code}:draft_latest",
        )

        previous = latest.get(key)
        if previous:
            current["tracelog"] = _append_trace(
                current.get("tracelog", ""),
                "latest_update_replaced_previous_draft_trace="
                + lean_raw_value(previous.get("tracelog", "")),
            )
        latest[key] = current

    return passthrough + list(latest.values())


def _annotate_official_append_rows(
    official_rows: list[dict],
    draft_sources: dict[str, list[dict]],
    phase: dict,
) -> list[dict]:
    """
    C is the official authority-letter history. Keep every C row and add trace
    when the same document was observed in A/B draft queues.
    """
    phase_code = phase.get("phase_code", phase.get("id", ""))
    annotated: list[dict] = []

    for row in official_rows:
        current = deepcopy(row)
        current["tracelog"] = _append_trace(
            current.get("tracelog", ""),
            f"flow={phase_code}:official_letter_append",
        )
        key = _skip_key(current)
        matches = draft_sources.get(key, []) if key else []
        if matches:
            sources = []
            record_ids = []
            for match in matches:
                source = lean_raw_value(match.get("_phase_code", ""))
                record_id = lean_raw_value(match.get("Record ID", ""))
                if source and source not in sources:
                    sources.append(source)
                if record_id and record_id not in record_ids:
                    record_ids.append(record_id)
            current["tracelog"] = _append_trace(
                current.get("tracelog", ""),
                "official_letter_matched_draft_sources="
                + ",".join(sources)
                + " draft_record_ids="
                + ",".join(record_ids),
            )
        annotated.append(current)

    return _dedupe_phase_c_rows(annotated, phase)


def _apply_abc_flow_rules(phase_results: list[tuple]) -> list[tuple]:
    """
    Business flow:
    A = draft needs redraft -> latest update only.
    B = draft pending signature -> latest update only.
    C = official letter from authority -> append all rows with trace history.
    """
    draft_sources: dict[str, list[dict]] = {}
    prepared: list[tuple] = []

    for phase, rows, col_list in phase_results:
        role = phase.get("flow_role", "")
        if role != "draft_latest":
            prepared.append((phase, rows, col_list))
            continue

        latest_rows = _latest_rows_by_document(rows, phase)
        phase_code = phase.get("phase_code", phase.get("id", ""))
        for row in latest_rows:
            key = _skip_key(row)
            if key:
                indexed = deepcopy(row)
                indexed["_phase_code"] = phase_code
                draft_sources.setdefault(key, []).append(indexed)
        prepared.append((phase, latest_rows, col_list))

    final_results: list[tuple] = []
    for phase, rows, col_list in prepared:
        if phase.get("flow_role") == "official_append":
            rows = _annotate_official_append_rows(rows, draft_sources, phase)
        final_results.append((phase, rows, col_list))

    return final_results


def _load_previous_sheet_rows(workbook_path: str, sheet_name: str) -> tuple[list[dict], list[str]]:
    """
    Read rows from a previously exported workbook sheet.
    Returns (rows, columns). Missing workbook/sheet returns empty data.
    """
    if not workbook_path or not os.path.exists(workbook_path):
        return [], []
    try:
        wb = openpyxl.load_workbook(workbook_path, data_only=False)
    except Exception as exc:
        logger.warning("Could not open previous workbook for merge [%s]: %s", workbook_path, exc)
        return [], []

    try:
        if sheet_name not in wb.sheetnames:
            return [], []
        ws = wb[sheet_name]
        raw_headers = [lean_raw_value(cell.value) for cell in ws[1]]
        headers = [h for h in raw_headers if h]
        if not headers:
            return [], []
        rows: list[dict] = []
        for values in ws.iter_rows(min_row=2, values_only=True):
            row = {}
            has_data = False
            for idx, header in enumerate(headers):
                value = values[idx] if idx < len(values) else ""
                if value is None:
                    value = ""
                if value != "":
                    has_data = True
                row[header] = value
            if has_data:
                rows.append(row)
        if sheet_name == "Văn bản đi đã phát hành":
            rows = _migrate_phase_record_ids(rows, "CPH", "DPH")
        return rows, headers
    except Exception as exc:
        logger.warning("Could not read previous workbook sheet [%s/%s]: %s", workbook_path, sheet_name, exc)
        return [], []
    finally:
        try:
            wb.close()
        except Exception:
            pass


def _merge_phase_c_historical_rows(
    current_rows: list[dict],
    previous_rows: list[dict],
    phase: dict,
) -> list[dict]:
    """
    Preserve phase C history across runs by merging prior exported rows with
    the current scrape result, then deduping by the official append key.
    """
    if not previous_rows:
        return _dedupe_phase_c_rows(current_rows, phase)

    merged: list[dict] = []
    for row in current_rows:
        merged.append(deepcopy(row))
    for row in previous_rows:
        carry = deepcopy(row)
        carry["tracelog"] = _append_trace(
            carry.get("tracelog", ""),
            "history=carried_forward_from_previous_export",
        )
        merged.append(carry)
    return _dedupe_phase_c_rows(merged, phase)


def _preserve_phase_c_history(
    phase_results: list[tuple],
    previous_excel_path: str,
) -> list[tuple]:
    """
    Phase C is append-only business history. If the current run only scrapes
    a recent N-day window, merge in rows from the previous export so older
    historical rows are not lost in the new workbook.
    """
    if not previous_excel_path:
        return phase_results

    preserved: list[tuple] = []
    for phase, rows, col_list in phase_results:
        if phase.get("flow_role") != "official_append":
            preserved.append((phase, rows, col_list))
            continue

        previous_rows, previous_cols = _load_previous_sheet_rows(previous_excel_path, phase["sheet_name"])
        merged_rows = _merge_phase_c_historical_rows(rows, previous_rows, phase)
        merged_cols = _build_column_list(list(dict.fromkeys(list(col_list) + list(previous_cols))))
        logger.info(
            "Phase [%s] historical merge: current=%d previous=%d merged=%d",
            phase.get("label", phase.get("id", "")),
            len(rows),
            len(previous_rows),
            len(merged_rows),
        )
        preserved.append((phase, merged_rows, merged_cols))

    return preserved


def _latest_existing_excel(output_root: str) -> str:
    if not output_root or not os.path.isdir(output_root):
        return ""
    candidates: list[str] = []
    for root, _dirs, files in os.walk(output_root):
        for name in files:
            if name.lower().endswith(".xlsx"):
                candidates.append(os.path.join(root, name))
    if not candidates:
        return ""
    candidates.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    return candidates[0]


def _resolve_base_excel_path(cfg: dict, checkpoint: dict, output_root: str) -> str:
    scrape_cfg = cfg.get("scrape", {}) if isinstance(cfg, dict) else {}
    requested = lean_raw_value(scrape_cfg.get("base_excel_path", ""))
    if requested and os.path.exists(requested):
        return requested
    from_checkpoint = lean_raw_value(checkpoint.get("last_excel", "")) if isinstance(checkpoint, dict) else ""
    if from_checkpoint and os.path.exists(from_checkpoint):
        return from_checkpoint
    return _latest_existing_excel(output_root)


# ---------------------------------------------------------------------------
# Excel export â€” multi-sheet
# ---------------------------------------------------------------------------

_HEADER_FILL   = PatternFill("solid", fgColor="1F4E79")   # dark blue
_HEADER_FONT   = Font(bold=True, color="FFFFFF", name="Tahoma", size=10)
_LIGHT_GRID    = Border(
    left=Side(style="thin", color="D9E2F3"),
    right=Side(style="thin", color="D9E2F3"),
    top=Side(style="thin", color="D9E2F3"),
    bottom=Side(style="thin", color="D9E2F3"),
)
_SHEET_FILLS   = {
    "Tra cứu":                     PatternFill("solid", fgColor="FCE4D6"),  # peach
    "Văn bản đi cần xử lý":       PatternFill("solid", fgColor="FFF2CC"),  # yellow
    "Văn bản đi đã xử lý":        PatternFill("solid", fgColor="DEEAF1"),  # blue
    "Văn bản đi đã phát hành":    PatternFill("solid", fgColor="E2EFDA"),  # green
}

_SEARCH_SHEET_NAME = "Tra cứu"
_SEARCH_COLUMNS = [
    "STT",
    "Sheet",
    "Sheet EN",
    "Record ID",
    "Ký hiệu",
    "Trích yếu",
    "Hình thức",
    "Người soạn thảo",
    "Ngày ban hành",
    "Ngày soạn thảo",
    "Nguồn",
    "Search Key",
]

_EXPORT_PHASE_ORDER = {
    "can_xu_ly": 1,
    "da_xu_ly": 2,
    "can_phat_hanh": 3,
}


def _display_header(col: str) -> str:
    return _DISPLAY_HEADERS.get(col, col)


def _row_identity_key(row: dict) -> str:
    record_id = lean_raw_value(row.get("Record ID", ""))
    if record_id:
        return f"rid:{record_id}"
    skip = _skip_key(row)
    if skip:
        return f"skip:{skip}"
    phase_c_fields = [
        _normalize_dedupe_text(row.get("Ký hiệu", "")),
        _normalize_dedupe_text(row.get("Trích yếu", "")),
        _normalize_dedupe_text(row.get("Hình thức", "")),
        _normalize_dedupe_text(row.get("Người soạn thảo", "")),
    ]
    if all(phase_c_fields):
        return "phasec:" + "|".join(phase_c_fields)
    return ""


def _load_previous_sheet_style_payload(workbook_path: str, sheet_name: str) -> dict:
    if not workbook_path or not os.path.exists(workbook_path):
        return {}
    try:
        wb = openpyxl.load_workbook(workbook_path)
    except Exception as exc:
        logger.warning("Could not open previous workbook for style preserve [%s]: %s", workbook_path, exc)
        return {}

    try:
        if sheet_name not in wb.sheetnames:
            return {}
        ws = wb[sheet_name]
        headers = [lean_raw_value(cell.value) for cell in ws[1]]
        header_to_col = {header: idx + 1 for idx, header in enumerate(headers) if header}
        payload = {
            "header_styles": {},
            "column_widths": {},
            "row_styles": {},
            "row_height_header": ws.row_dimensions[1].height,
            "freeze_panes": ws.freeze_panes,
            "auto_filter_ref": ws.auto_filter.ref,
        }
        for header, col_idx in header_to_col.items():
            cell = ws.cell(row=1, column=col_idx)
            payload["header_styles"][header] = {
                "style": shallow_copy(cell._style),
                "font": shallow_copy(cell.font),
                "fill": shallow_copy(cell.fill),
                "alignment": shallow_copy(cell.alignment),
                "border": shallow_copy(cell.border),
                "comment": shallow_copy(cell.comment) if cell.comment else None,
            }
            payload["column_widths"][header] = ws.column_dimensions[get_column_letter(col_idx)].width

        for ri in range(2, ws.max_row + 1):
            row_map = {}
            has_data = False
            for header, col_idx in header_to_col.items():
                value = ws.cell(row=ri, column=col_idx).value
                if value not in (None, ""):
                    has_data = True
                row_map[header] = value if value is not None else ""
            if not has_data:
                continue
            key = _row_identity_key(row_map)
            if not key:
                continue
            cell_styles = {}
            for header, col_idx in header_to_col.items():
                cell = ws.cell(row=ri, column=col_idx)
                cell_styles[header] = {
                    "style": shallow_copy(cell._style),
                    "font": shallow_copy(cell.font),
                    "fill": shallow_copy(cell.fill),
                    "alignment": shallow_copy(cell.alignment),
                    "border": shallow_copy(cell.border),
                    "comment": shallow_copy(cell.comment) if cell.comment else None,
                }
            payload["row_styles"][key] = {
                "height": ws.row_dimensions[ri].height,
                "cells": cell_styles,
            }
        return payload
    except Exception as exc:
        logger.warning("Could not read previous workbook styles [%s/%s]: %s", workbook_path, sheet_name, exc)
        return {}
    finally:
        try:
            wb.close()
        except Exception:
            pass


def _apply_cell_style(target_cell, style_payload: dict | None) -> None:
    if not style_payload:
        return
    style_obj = style_payload.get("style")
    if style_obj is not None:
        try:
            target_cell._style = shallow_copy(style_obj)
        except Exception:
            pass
    for field in ("font", "fill", "alignment", "border"):
        style_part = style_payload.get(field)
        if style_part is None:
            continue
        try:
            setattr(target_cell, field, shallow_copy(style_part))
        except Exception:
            continue
    comment = style_payload.get("comment")
    if comment is not None:
        try:
            target_cell.comment = shallow_copy(comment)
        except Exception:
            pass


def _safe_get_alignment(cell):
    try:
        return cell.alignment
    except Exception:
        return None

def _write_sheet(
    ws,
    rows: list[dict],
    col_list: list[str],
    sheet_name: str,
    previous_excel_path: str = "",
) -> None:
    """Write rows to an openpyxl worksheet with formatting."""
    row_fill = _SHEET_FILLS.get(sheet_name, PatternFill("solid", fgColor="FFFFFF"))
    previous_style_payload = _load_previous_sheet_style_payload(previous_excel_path, sheet_name)
    compact_width_overrides = {
        "STT": 6,
        "Record ID": 18,
        "Files": 8,
    }
    width_caps = {
        "STT": 6,
        "Record ID": 24,
        "Files": 10,
    }

    # Header row
    for ci, col in enumerate(col_list, start=1):
        cell = ws.cell(row=1, column=ci, value=_display_header(col))
        header_style = previous_style_payload.get("header_styles", {}).get(_display_header(col))
        if header_style:
            _apply_cell_style(cell, header_style)
            current_alignment = _safe_get_alignment(cell)
            if current_alignment:
                try:
                    cell.alignment = shallow_copy(current_alignment.copy(wrapText=True))
                except Exception:
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        else:
            cell.fill  = _HEADER_FILL
            cell.font  = _HEADER_FONT
            cell.border = _LIGHT_GRID
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = max(previous_style_payload.get("row_height_header") or 0, 24)

    # Data rows
    for ri, row in enumerate(rows, start=2):
        estimated_lines = 1
        row_key = _row_identity_key(row)
        previous_row_style = previous_style_payload.get("row_styles", {}).get(row_key, {})
        for ci, col in enumerate(col_list, start=1):
            val = row.get(col, "")
            cell = ws.cell(row=ri, column=ci, value=val)
            prev_cell_style = previous_row_style.get("cells", {}).get(_display_header(col))
            if prev_cell_style:
                _apply_cell_style(cell, prev_cell_style)
                current_alignment = _safe_get_alignment(cell)
                if current_alignment:
                    try:
                        cell.alignment = current_alignment.copy(wrapText=True, vertical="top")
                    except Exception:
                        cell.alignment = Alignment(vertical="top", wrap_text=True)
                else:
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
            else:
                cell.font = Font(name="Tahoma", size=10)
                cell.fill = row_fill
                cell.border = _LIGHT_GRID
                cell.alignment = Alignment(vertical="top", wrap_text=True)
            text = str(val or "")
            logical_lines = max(1, len(text.splitlines()))
            visual_lines = max(1, (len(text) // 35) + 1) if text else 1
            estimated_lines = max(estimated_lines, logical_lines, visual_lines)
        previous_height = previous_row_style.get("height") or 0
        ws.row_dimensions[ri].height = min(max(previous_height, 18, estimated_lines * 15), 120)

    # Auto-width columns
    for ci, col in enumerate(col_list, start=1):
        display_col = _display_header(col)
        max_len = len(display_col)
        for ri in range(2, len(rows) + 2):
            v = str(ws.cell(row=ri, column=ci).value or "")
            longest_line = max((len(part) for part in v.splitlines()), default=0)
            max_len = max(max_len, longest_line)
        if col in compact_width_overrides:
            width = compact_width_overrides[col]
        else:
            width = max_len + 2
        previous_width = previous_style_payload.get("column_widths", {}).get(display_col) or 0
        ws.column_dimensions[get_column_letter(ci)].width = min(max(width, previous_width), width_caps.get(col, 50))

    # Freeze header row
    ws.freeze_panes = previous_style_payload.get("freeze_panes") or "A2"

    # Auto-filter
    if rows:
        ws.auto_filter.ref = previous_style_payload.get("auto_filter_ref") or f"A1:{get_column_letter(len(col_list))}1"

def _sort_export_phase_results(phase_results: list[tuple]) -> list[tuple]:
    return sorted(
        phase_results,
        key=lambda item: _EXPORT_PHASE_ORDER.get(lean_raw_value(item[0].get("id", "")), 999),
    )


def _build_search_sheet_rows(phase_results: list[tuple]) -> list[dict]:
    rows: list[dict] = []
    seq = 1
    for phase, phase_rows, _ in phase_results:
        sheet_name = lean_raw_value(phase.get("sheet_name", ""))
        sheet_name_en = lean_raw_value(phase.get("sheet_name_en", ""))
        for row in phase_rows:
            record_id = lean_raw_value(row.get("Record ID", ""))
            ky_hieu = lean_raw_value(row.get("Ký hiệu", ""))
            trich_yeu = lean_raw_value(row.get("Trích yếu", ""))
            hinh_thuc = lean_raw_value(row.get("Hình thức", ""))
            nguoi_soan = lean_raw_value(row.get("Người soạn thảo", ""))
            ngay_ban_hanh = lean_raw_value(row.get("Ngày ban hành", ""))
            ngay_soan = lean_raw_value(row.get("Ngày soạn thảo", ""))
            nguon = lean_raw_value(row.get("Nguồn", "")) or lean_raw_value(phase.get("label", ""))
            search_key = " | ".join(
                part for part in [record_id, ky_hieu, trich_yeu, hinh_thuc, nguoi_soan, sheet_name] if part
            )
            rows.append(
                {
                    "STT": seq,
                    "Sheet": sheet_name,
                    "Sheet EN": sheet_name_en,
                    "Record ID": record_id,
                    "Ký hiệu": ky_hieu,
                    "Trích yếu": trich_yeu,
                    "Hình thức": hinh_thuc,
                    "Người soạn thảo": nguoi_soan,
                    "Ngày ban hành": ngay_ban_hanh,
                    "Ngày soạn thảo": ngay_soan,
                    "Nguồn": nguon,
                    "Search Key": search_key,
                }
            )
            seq += 1
    return rows


def _export_excel(
    output_root: str,
    phase_results: list[tuple],
    previous_excel_path: str = "",
) -> str:
    """
    Write multi-sheet Excel workbook.
    phase_results: list of (phase_dict, rows, col_list)
    Returns path to written file.
    """
    timestamp = datetime.now().strftime("%Y%m%d_%I.%M_%p")
    filename  = f"VBDI_{timestamp}.xlsx"
    filepath  = os.path.join(output_root, filename)
    phase_results = _apply_abc_flow_rules(phase_results)
    phase_results = _preserve_phase_c_history(phase_results, previous_excel_path)
    phase_results = _sort_export_phase_results(phase_results)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)  # remove default sheet

    search_rows = _build_search_sheet_rows(phase_results)
    search_ws = wb.create_sheet(_SEARCH_SHEET_NAME)
    _write_sheet(
        search_ws,
        search_rows,
        list(_SEARCH_COLUMNS),
        _SEARCH_SHEET_NAME,
        previous_excel_path=previous_excel_path,
    )
    logger.info("Sheet '%s': %d rows, %d columns", _SEARCH_SHEET_NAME, len(search_rows), len(_SEARCH_COLUMNS))

    for phase, rows, col_list in phase_results:
        sheet_name = phase["sheet_name"]
        ws = wb.create_sheet(sheet_name)
        _write_sheet(
            ws,
            rows,
            col_list,
            sheet_name,
            previous_excel_path=previous_excel_path,
        )
        logger.info("Sheet '%s': %d rows, %d columns", sheet_name, len(rows), len(col_list))

    wb.save(filepath)
    logger.info("Excel saved: %s", filepath)
    return filepath


# ---------------------------------------------------------------------------
# Main task
# ---------------------------------------------------------------------------

async def run_vb_di_task(cfg: Optional[dict] = None) -> None:
    _, work_dir, _ = _layout_dirs()

    logger.info("=" * 60)
    logger.info("STC VB Di â€” 3-phase scraper starting %s",
                datetime.now().strftime("%Y-%m-%d %H:%M"))

    if cfg is None:
        config_path = resolve_config_path()
        logger.info("Config path: %s", config_path)
        cfg = load_config()

    # Output
    scrape_cfg  = cfg.get("scrape", {})
    output_root = scrape_cfg.get("output_root", "").strip()
    if not output_root or not os.path.isdir(output_root):
        output_root = os.path.join(work_dir, "processed")
        os.makedirs(output_root, exist_ok=True)
    year_dir = _year_bucket(output_root)

    # Checkpoint
    cp_path   = os.path.join(work_dir, _CHECKPOINT_FILE)
    checkpoint = load_checkpoint(cp_path)
    if _migrate_checkpoint_record_ids(checkpoint):
        logger.info("Checkpoint migration: updated can_phat_hanh record ids from CPH to DPH")
        save_checkpoint(cp_path, checkpoint)
    if cfg.get("scrape", {}).get("force_rescrape") or not _phase_resume_enabled(cfg):
        checkpoint["phases"] = {}
        checkpoint["run_started"] = datetime.now().strftime("%Y-%m-%d %H:%M")
        save_checkpoint(cp_path, checkpoint)

    logger.info("Output root: %s", output_root)
    logger.info("Year output folder: %s", year_dir)

    browser_cfg = cfg.get("browser", {})
    lock_phase_ids = [phase["id"] for phase in _PHASES]
    run_lock = _MainFlowRunLock(lock_phase_ids)
    run_lock.acquire()
    final_lock_status = "finished"
    launch_kwargs = {
        "headless": browser_cfg.get("headless", False),
        "args": [
            "--ignore-certificate-errors",
            "--no-sandbox",
            "--disable-blink-features=AutomationControlled",
        ],
    }
    executable_path = str(browser_cfg.get("executable_path", "") or "").strip()
    if executable_path:
        launch_kwargs["executable_path"] = executable_path
    async with async_playwright() as pw:
        browser = await pw.chromium.launch(**launch_kwargs)
        ctx = await browser.new_context(
            ignore_https_errors=True,
            viewport={"width": 1440, "height": 900},
        )
        page: Optional[Page] = None

        try:
            phase_results: list[tuple] = []

            for phase in _PHASES:
                phase_id = phase["id"]
                phase_cp = checkpoint.get("phases", {}).get(phase_id, {})

                # Skip if already done in this session
                if phase_cp.get("done") and not cfg.get("scrape", {}).get("force_rescrape"):
                    logger.info("Phase [%s] already done (%d rows) â€” skipping",
                                phase["label"], phase_cp.get("total_rows", 0))
                    # Reload from checkpoint
                    saved_rows = phase_cp.get("rows_so_far", [])
                    saved_cols = _build_column_list(list(_BASE_COLUMNS))
                    phase_results.append((phase, saved_rows, saved_cols))
                    continue

                rows: list[dict] = []
                col_list: list[str] = _build_column_list([])
                attempt_limit = 3
                for attempt in range(1, attempt_limit + 1):
                    if attempt > 1:
                        checkpoint.setdefault("phases", {}).pop(phase_id, None)
                        save_checkpoint(cp_path, checkpoint)
                    if page is not None:
                        try:
                            await page.close()
                        except Exception:
                            pass
                    page = await _open_portal_page(ctx, cfg)

                    navigated = await _navigate_phase(page, phase)
                    if not navigated:
                        if attempt < attempt_limit:
                            logger.warning(
                                "Phase [%s] navigation failed on attempt %d/%d â€” retrying",
                                phase["label"],
                                attempt,
                                attempt_limit,
                            )
                            continue
                        logger.warning("Phase [%s] navigation failed â€” skipping", phase["label"])
                        rows, col_list = [], _build_column_list([])
                        break

                    rows, col_list = await _scrape_phase(page, phase, cfg, checkpoint)
                    if _phase_result_needs_retry(phase, rows) and attempt < attempt_limit:
                        logger.warning(
                            "Phase [%s] suspicious row count (%d) on attempt %d/%d â€” retrying fresh page",
                            phase["label"],
                            len(rows),
                            attempt,
                            attempt_limit,
                        )
                        continue
                    break

                phase_results.append((phase, rows, col_list))

                # Save checkpoint after each phase
                save_checkpoint(cp_path, checkpoint)

            # Export Excel
            total_rows_raw = sum(len(r) for _, r, _ in phase_results)
            total_rows_final = sum(len(r) for _, r, _ in _apply_abc_flow_rules(list(phase_results)))
            if total_rows_final == 0:
                logger.warning("No rows scraped across all phases â€” exporting empty workbook")
            previous_excel_path = _resolve_base_excel_path(cfg, checkpoint, output_root)
            if previous_excel_path:
                logger.info("Base Excel for append/history merge: %s", previous_excel_path)
            excel_path = _export_excel(year_dir, phase_results, previous_excel_path=previous_excel_path)
            checkpoint["last_excel"] = excel_path
            checkpoint["last_run"]   = datetime.now().strftime("%Y-%m-%d %H:%M")
            checkpoint["run_finished"] = checkpoint["last_run"]
            save_checkpoint(cp_path, checkpoint)
            logger.info("Total rows across all phases (raw): %d", total_rows_raw)
            logger.info("Total rows across all phases (post-flow): %d", total_rows_final)
            logger.info("Excel: %s", excel_path)

        except STCSoftStopRequested:
            logger.info("Soft stop â€” checkpoint saved")
            save_checkpoint(cp_path, checkpoint)
            final_lock_status = "stopped"
        except Exception as exc:
            logger.exception("Unexpected error: %s", exc)
            save_checkpoint(cp_path, checkpoint)
            final_lock_status = "error"
            raise
        finally:
            if page is not None:
                try:
                    await page.close()
                except Exception:
                    pass
            await ctx.close()
            await browser.close()

    run_lock.release(final_lock_status)

    logger.info("VB Di task finished %s", datetime.now().strftime("%Y-%m-%d %H:%M"))


async def _collect_scope_probe_snapshot(scope: Any) -> dict:
    try:
        return await scope.evaluate(
            """() => {
                const readText = (node) => String(
                    node ? (node.innerText || node.textContent || "") : ""
                ).trim();
                const readValue = (selector) => {
                    const el = document.querySelector(selector);
                    if (!el) return "";
                    return String(el.value ?? el.getAttribute("value") ?? "").trim();
                };
                const hasVisibleBox = (node) => !!(node && (node.offsetParent || node.getClientRects().length));
                const tables = Array.from(document.querySelectorAll("table")).slice(0, 30).map((table, index) => {
                    const headers = Array.from(table.querySelectorAll("thead th, thead td"))
                        .map((cell) => readText(cell))
                        .filter(Boolean);
                    const tbodyRows = Array.from(table.querySelectorAll("tbody tr"));
                    const rows = tbodyRows.filter((row) => !row.querySelector("td.dataTables_empty"));
                    const rowActions = rows.slice(0, 5).map((row, rowIndex) => ({
                        rowIndex,
                        rowText: readText(row).slice(0, 240),
                        attrs: {
                            id: row.id || "",
                            flyid: String(row.getAttribute("flyid") || row.getAttribute("FlyID") || ""),
                            onclick: String(row.getAttribute("onclick") || "").slice(0, 240),
                            href: String(row.getAttribute("href") || "").slice(0, 240),
                            roleType: String(row.getAttribute("role_type_code") || ""),
                            statusid: String(row.getAttribute("statusid") || row.getAttribute("StatusId") || ""),
                        },
                        actions: Array.from(
                            row.querySelectorAll("a, button, input[type='button'], input[type='submit'], [onclick]")
                        )
                            .slice(0, 8)
                            .map((el) => ({
                                tag: el.tagName || "",
                                text: readText(el).slice(0, 160),
                                id: el.id || "",
                                cls: String(el.className || "").slice(0, 160),
                                href: String(el.getAttribute("href") || "").slice(0, 240),
                                onclick: String(el.getAttribute("onclick") || "").slice(0, 240),
                                visible: hasVisibleBox(el),
                            })),
                    }));
                    const firstRows = rows.slice(0, 3).map((row) =>
                        Array.from(row.querySelectorAll("td"))
                            .map((cell) => readText(cell))
                            .filter((value) => value !== "")
                    );
                    return {
                        index,
                        id: table.id || "",
                        className: table.className || "",
                        visible: !!(table.offsetParent || table.getClientRects().length),
                        ariaHidden: String(table.getAttribute("aria-hidden") || ""),
                        style: String(table.getAttribute("style") || "").slice(0, 240),
                        wrapperId: String((table.closest(".dataTables_wrapper") || {}).id || ""),
                        wrapperVisible: hasVisibleBox(table.closest(".dataTables_wrapper")),
                        hasFlyIdRow: rows.some((row) => !!row.getAttribute("flyid") || !!row.getAttribute("FlyID")),
                        tbodyRowCount: tbodyRows.length,
                        dataTablesEmptyText: readText(table.querySelector("td.dataTables_empty")).slice(0, 240),
                        infoText: readText(
                            document.querySelector(`#${table.id}_info`)
                            || table.closest(".dataTables_wrapper")?.querySelector(".dataTables_info")
                        ).slice(0, 240),
                        sampleRowAttrs: rows.slice(0, 3).map((row) => ({
                            flyid: String(row.getAttribute("flyid") || row.getAttribute("FlyID") || ""),
                            statusid: String(row.getAttribute("statusid") || row.getAttribute("StatusId") || ""),
                            roleType: String(row.getAttribute("role_type_code") || ""),
                        })),
                        headers,
                        rowCount: rows.length,
                        firstRows,
                        rowActions,
                        outerHtmlSnippet: String(table.outerHTML || "").slice(0, 2000),
                    };
                });
                const selects = Array.from(document.querySelectorAll("select")).slice(0, 12).map((sel) => ({
                    id: sel.id || "",
                    name: sel.name || "",
                    value: String(sel.value || ""),
                    options: Array.from(sel.options).slice(0, 10).map((opt) => ({
                        value: String(opt.value || ""),
                        text: readText(opt),
                        selected: !!opt.selected,
                    })),
                }));
                const actions = Array.from(document.querySelectorAll("a, button, input[type='button'], input[type='submit']"))
                    .map((el) => ({
                        text: readText(el).slice(0, 140),
                        id: el.id || "",
                        href: String(el.getAttribute("href") || "").slice(0, 240),
                        onclick: String(el.getAttribute("onclick") || "").slice(0, 240),
                    }))
                    .filter((item) => {
                        const blob = (item.text + " " + item.href + " " + item.onclick).toLowerCase();
                        return /vanban_di|van_ban_da_xu_ly|banhanh|choxuly|canhan|chon|showlist|link\\(/i.test(blob);
                    })
                    .slice(0, 30);
                const runtimeKeys = Object.keys(window)
                    .filter((key) => /vbdi|vanban|xuly|banhanh|choxuly|canhan|showlist|datatable|dt_basic|submenu|oldit/i.test(key))
                    .slice(0, 120);
                const datatableNodes = Array.from(document.querySelectorAll(
                    "#dt_basic, #dt_basic_wrapper, #dt_basic_info, .dataTables_wrapper, .dataTables_info"
                ))
                    .slice(0, 20)
                    .map((el) => ({
                        tag: el.tagName || "",
                        id: el.id || "",
                        cls: String(el.className || "").slice(0, 200),
                        text: readText(el).slice(0, 600),
                        visible: hasVisibleBox(el),
                    }));
                return {
                    url: window.location.href,
                    title: document.title || "",
                    breadcrumb: readText(document.querySelector("#menu_breadcrumb")),
                    titleMenu: readText(document.querySelector("#title_menu")),
                    hideKho: readValue("#hide_kho"),
                    hideTrangThai: readValue("#hide_trang_thai"),
                    hideDocId: readValue("#hide_docid"),
                    bodyChars: document.body ? String(document.body.innerText || document.body.textContent || "").length : 0,
                    functions: {
                        link: typeof window.link === "function",
                        showListVBTK: typeof window.showListVBTK === "function",
                        showListVanBanByThongKe: typeof window.showListVanBanByThongKe === "function",
                        vbdiQuickSearch: typeof window.vbdi_quickSearch === "function",
                        clickSubMenuVbDi: typeof window.clickSubMenuVbDi === "function",
                    },
                    runtimeKeys,
                    datatableNodes,
                    tables,
                    selects,
                    actions,
                    bodySnippet: readText(document.body).slice(0, 3000),
                };
            }"""
        )
    except Exception as exc:
        return {"error": str(exc)}


async def _collect_live_probe_snapshot(page: Page) -> dict:
    page_snapshot = await _collect_scope_probe_snapshot(page)
    if "url" not in page_snapshot:
        page_snapshot["url"] = page.url

    frame_snapshots: list[dict] = []
    for index, frame in enumerate(page.frames):
        if frame == page.main_frame:
            continue
        snap = await _collect_scope_probe_snapshot(frame)
        snap["frameIndex"] = index
        snap["frameUrl"] = frame.url
        frame_snapshots.append(snap)

    resolved_scope_snapshot = {}
    resolved_scope_kind = ""
    try:
        resolved_scope = await _resolve_table_scope(page, timeout_ms=4000)
        if resolved_scope is not None:
            resolved_scope_snapshot = await _collect_scope_probe_snapshot(resolved_scope)
            resolved_scope_kind = "frame" if hasattr(resolved_scope, "url") else "page"
    except Exception as exc:
        resolved_scope_snapshot = {"error": str(exc)}

    return {
        "page": page_snapshot,
        "frames": frame_snapshots,
        "resolved_scope_kind": resolved_scope_kind,
        "resolved_scope": resolved_scope_snapshot,
    }


async def _run_live_header_probe(cfg: dict) -> str:
    _, work_dir, _ = _layout_dirs()
    probe_dir = os.path.join(work_dir, ".tmp", "live_header_probe")
    os.makedirs(probe_dir, exist_ok=True)

    browser_cfg = cfg.get("browser", {})
    launch_kwargs = {
        "headless": browser_cfg.get("headless", False),
        "args": [
            "--ignore-certificate-errors",
            "--no-sandbox",
            "--disable-blink-features=AutomationControlled",
        ],
    }
    executable_path = str(browser_cfg.get("executable_path", "") or "").strip()
    if executable_path:
        launch_kwargs["executable_path"] = executable_path

    candidates = [
        {
            "probe_id": "menu_vanban_di",
            "script": """link("m2795","DBny4Y9y4B1Y4B1V5EalCEbvTt9y4B1Y4B1V5Eal6B1a53W.",""," ",0,0,"&4c9lTFLwDctm=2&6yXl=vanban_di&TFbm5B5xCcLw6B9k=0");""",
        },
        {
            "probe_id": "queue_vanban_di_choxuly",
            "script": """link("m2795","DBny4Y9y4B1Y4B1V5EalCEbvTt9y4B1Y4B1V5Eal6B1a53W.",""," ",0,0,"&4c9lTFLwDctm=2&6yXl=vanban_di_choxuly&TFbm5B5xCcLw6B9k=0");""",
        },
        {
            "probe_id": "queue_vanban_di_canhan",
            "script": """link("m2795","DBny4Y9y4B1Y4B1V5EalCEbvTt9y4B1Y4B1V5Eal6B1a53W.",""," ",0,0,"&4c9lTFLwDctm=2&6yXl=vanban_di_canhan&TFbm5B5xCcLw6B9k=0");""",
        },
        {
            "probe_id": "queue_vanban_di_da_banhanh",
            "script": """link("m2796","DBny4Y9y4B1Y4B1V5EalCEbvTt9y4B1Y4B1V5Eal6B1a53W.",""," ",0,0,"&4c9lTFLwDctm=2&6yXl=vanban_di_da_banhanh&TFbm5B5xCcLw6B9k=0");""",
        },
        {
            "probe_id": "queue_van_ban_da_xu_ly",
            "script": """link("m2797","DBny4Y9aDx9y4B1V4ctkJybk5EA0",""," ",0,0,"&4c9lTFLwDctm=2&6yXl=VAN_BAN_DA_XU_LY&CE9X635XCcHXCW..=2&TFbm5B5xCcLw6B9k=0");""",
        },
        {
            "probe_id": "direct_m2282_vanban_di",
            "script": """window.location.href="main?IzL1Dx9w5BxmCEtw5A9c6Bnb=CEt1CzAwJyHx4yjbTq9vCBtuTt9fCcPbUo..&IyLlCc5f5w5fCES.=DBny4Y9y4B1Y4B1V5EalCEbvTt9y4B1Y4B1V5Eal6B1a53W.&CBAkTA9f5o..=m2282&4c9lTFLwDctm=2&6yXl=vanban_di";""",
        },
        {
            "probe_id": "direct_m2282_vanban_di_choxuly",
            "script": """window.location.href="main?IzL1Dx9w5BxmCEtw5A9c6Bnb=CEt1CzAwJyHx4yjbTq9vCBtuTt9fCcPbUo..&IyLlCc5f5w5fCES.=DBny4Y9y4B1Y4B1V5EalCEbvTt9y4B1Y4B1V5Eal6B1a53W.&CBAkTA9f5o..=m2282&4c9lTFLwDctm=2&6yXl=vanban_di_choxuly";""",
        },
        {
            "probe_id": "direct_m2282_vanban_di_canhan",
            "script": """window.location.href="main?IzL1Dx9w5BxmCEtw5A9c6Bnb=CEt1CzAwJyHx4yjbTq9vCBtuTt9fCcPbUo..&IyLlCc5f5w5fCES.=DBny4Y9y4B1Y4B1V5EalCEbvTt9y4B1Y4B1V5Eal6B1a53W.&CBAkTA9f5o..=m2282&4c9lTFLwDctm=2&6yXl=vanban_di_canhan";""",
        },
        {
            "probe_id": "direct_m2282_vanban_di_da_banhanh",
            "script": """window.location.href="main?IzL1Dx9w5BxmCEtw5A9c6Bnb=CEt1CzAwJyHx4yjbTq9vCBtuTt9fCcPbUo..&IyLlCc5f5w5fCES.=DBny4Y9y4B1Y4B1V5EalCEbvTt9y4B1Y4B1V5Eal6B1a53W.&CBAkTA9f5o..=m2282&4c9lTFLwDctm=2&6yXl=vanban_di_da_banhanh";""",
        },
        {
            "probe_id": "direct_m2295_van_ban_da_xu_ly",
            "script": """window.location.href="main?IzL1Dx9w5BxmCEtw5A9c6Bnb=CEt1CzAwJyHx4yjbTq9vCBtuTt9fCcPbUo..&IyLlCc5f5w5fCES.=DBny4Y9aDx9y4B1V4ctkJybk5EA0&CBAkTA9f5o..=m2295&4c9lTFLwDctm=2&6yXl=VAN_BAN_DA_XU_LY";""",
        },
    ]

    results: list[dict] = []
    portal_url = str(cfg.get("stc_portal", {}).get("url", "")).strip() or "https://qlvb.tphcm.gov.vn/qlvbdh/main"

    async with async_playwright() as pw:
        browser = await pw.chromium.launch(**launch_kwargs)
        ctx = await browser.new_context(
            ignore_https_errors=True,
            viewport={"width": 1440, "height": 900},
        )
        page = await ctx.new_page()
        page.on("dialog", lambda dialog: asyncio.create_task(_safe_dismiss_dialog(dialog)))
        await _block_noise(page)

        try:
            if not await _login(page, cfg):
                raise RuntimeError("Login failed during live header probe")

            for candidate in candidates:
                probe_id = candidate["probe_id"]
                await page.goto(portal_url, wait_until="domcontentloaded", timeout=30000)
                try:
                    await page.wait_for_load_state("networkidle", timeout=8000)
                except Exception:
                    pass
                await page.wait_for_timeout(1200)

                outcome = {"probe_id": probe_id, "script": candidate["script"]}
                try:
                    await page.evaluate(
                        """(raw) => {
                            const code = String(raw || "").trim().replace(/^javascript\\s*:/i, "");
                            if (!code) return;
                            (0, eval)(code);
                        }""",
                        candidate["script"],
                    )
                    try:
                        await page.wait_for_load_state("domcontentloaded", timeout=10000)
                    except Exception:
                        pass
                    try:
                        await page.wait_for_load_state("networkidle", timeout=6000)
                    except Exception:
                        pass
                    await page.wait_for_timeout(1800)
                except Exception as exc:
                    outcome["action_error"] = str(exc)

                outcome["snapshot"] = await _collect_live_probe_snapshot(page)
                results.append(outcome)

        finally:
            await ctx.close()
            await browser.close()

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_path = os.path.join(probe_dir, f"live_header_probe_{timestamp}.json")
    with open(output_path, "w", encoding="utf-8") as fh:
        json.dump(results, fh, ensure_ascii=False, indent=2)
    logger.info("Live header probe saved: %s", output_path)
    return output_path


async def _run_phase_surface_probe(cfg: dict, phase_id: str) -> str:
    _, work_dir, _ = _layout_dirs()
    probe_dir = os.path.join(work_dir, ".tmp", "phase_surface_probe")
    os.makedirs(probe_dir, exist_ok=True)

    browser_cfg = cfg.get("browser", {})
    launch_kwargs = {
        "headless": browser_cfg.get("headless", False),
        "args": [
            "--ignore-certificate-errors",
            "--no-sandbox",
            "--disable-blink-features=AutomationControlled",
        ],
    }
    executable_path = str(browser_cfg.get("executable_path", "") or "").strip()
    if executable_path:
        launch_kwargs["executable_path"] = executable_path

    phase = next((item for item in _PHASES if item.get("id") == phase_id), None)
    if phase is None:
        raise ValueError(f"Unknown phase: {phase_id}")

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    payload: dict[str, Any] = {
        "phase_id": phase_id,
        "timestamp": timestamp,
        "navigated": False,
        "snapshot": {},
        "screenshot": "",
        "html": "",
    }

    async with async_playwright() as pw:
        browser = await pw.chromium.launch(**launch_kwargs)
        ctx = await browser.new_context(
            ignore_https_errors=True,
            viewport={"width": 1440, "height": 900},
        )
        page = await ctx.new_page()
        page.on("dialog", lambda dialog: asyncio.create_task(_safe_dismiss_dialog(dialog)))
        await _block_noise(page)

        try:
            if not await _login(page, cfg):
                raise RuntimeError("Login failed during phase surface probe")

            payload["navigated"] = await _navigate_phase(page, phase)
            await page.wait_for_timeout(2500)
            payload["snapshot"] = await _collect_live_probe_snapshot(page)

            png_path = os.path.join(probe_dir, f"{timestamp}_{phase_id}.png")
            html_path = os.path.join(probe_dir, f"{timestamp}_{phase_id}.html")
            try:
                await page.screenshot(path=png_path, full_page=True, timeout=6000)
                payload["screenshot"] = png_path
            except Exception as exc:
                payload["screenshot_error"] = str(exc)
            try:
                with open(html_path, "w", encoding="utf-8") as fh:
                    fh.write(await page.content())
                payload["html"] = html_path
            except Exception as exc:
                payload["html_error"] = str(exc)
        finally:
            await ctx.close()
            await browser.close()

    output_path = os.path.join(probe_dir, f"{timestamp}_{phase_id}.json")
    with open(output_path, "w", encoding="utf-8") as fh:
        json.dump(payload, fh, ensure_ascii=False, indent=2)
    logger.info("Phase surface probe saved: %s", output_path)
    return output_path


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    import argparse

    def _filter_requested_phases(single_phase: str | None, phase_csv: str | None) -> None:
        requested: list[str] = []
        if phase_csv:
            requested.extend(
                item.strip()
                for item in str(phase_csv).split(",")
                if item.strip()
            )
        if single_phase:
            requested.append(single_phase)
        if not requested:
            return
        ordered = []
        seen = set()
        for item in requested:
            if item not in seen:
                ordered.append(item)
                seen.add(item)
        _PHASES[:] = [p for p in _PHASES if p["id"] in seen]
        _PHASES.sort(key=lambda p: ordered.index(p["id"]) if p["id"] in ordered else 999)

    ap = argparse.ArgumentParser(description="STC VB Di â€” 3-phase scraper")
    ap.add_argument("--detached",         action="store_true")
    ap.add_argument("--reset-checkpoint", action="store_true",
                    help="Clear checkpoint before run (full re-scrape)")
    ap.add_argument("--phase",            choices=["can_xu_ly","can_phat_hanh","da_xu_ly"],
                    help="Run only one specific phase")
    ap.add_argument("--phases",
                    help="Run a comma-separated subset of phases, for example can_xu_ly,da_xu_ly")
    ap.add_argument("--date-scope-days",  type=int, default=None,
                    help="Override scrape.date_scope_days for phase C (0=all, default from config if omitted)")
    ap.add_argument("--base-excel",       default=None,
                    help="Optional base Excel path for phase C historical append. Default: checkpoint last_excel, then latest workbook.")
    ap.add_argument("--probe-live-headers", action="store_true",
                    help="Probe real portal VB Di queues and dump live headers/runtime snapshot")
    ap.add_argument("--probe-phase-surface", choices=["can_xu_ly","can_phat_hanh","da_xu_ly"],
                    help="Login, navigate one phase with production flow, then dump the live surface snapshot")
    args = ap.parse_args()

    if args.reset_checkpoint:
        _, work_dir, _ = _layout_dirs()
        cp = os.path.join(work_dir, _CHECKPOINT_FILE)
        if os.path.exists(cp):
            os.remove(cp)
            print("[vb_di] Checkpoint cleared â€” full re-scrape on next run")

    _filter_requested_phases(args.phase, args.phases)

    if args.probe_live_headers:
        asyncio.run(_run_live_header_probe(load_config()))
    elif args.probe_phase_surface:
        asyncio.run(_run_phase_surface_probe(load_config(), args.probe_phase_surface))
    else:
        cfg = load_config()
        if args.date_scope_days is not None:
            cfg.setdefault("scrape", {})["date_scope_days"] = int(args.date_scope_days)
        if args.base_excel is not None:
            cfg.setdefault("scrape", {})["base_excel_path"] = str(args.base_excel or "").strip()
        asyncio.run(run_vb_di_task(cfg))

