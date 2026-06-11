# -*- coding: utf-8 -*-
"""
daily_task_vb.py Ã¢â‚¬â€ STC Portal Ã‚Â· TÃ¡ÂºÂ£i VÃ„Æ’n BÃ¡ÂºÂ£n Ã„ÂÃ¡ÂºÂ¿n ChÃ¡Â»Â XÃ¡Â»Â­ LÃƒÂ½
===========================================================

LUÃ¡Â»â€™NG TÃ¡Â»â€NG QUÃƒÂT
Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
  [1]  KhÃ¡Â»Å¸i tÃ¡ÂºÂ¡o   : load config, tÃ¡ÂºÂ¡o thÃ†Â° mÃ¡Â»Â¥c, load checkpoint resume
  [2]  Self-check  : tÃ¡Â»Â± Ã„â€˜Ã¡Â»â„¢ng chÃ¡ÂºÂ¡y Ruff lint + Black format-check khi khÃ¡Â»Å¸i Ã„â€˜Ã¡Â»â„¢ng
  [3]  Browser     : launch Chromium headless, chÃ¡ÂºÂ·n noise (image/font/css)
  [4]  Login       : Ã„â€˜iÃ¡Â»Ân username/password, submit, chÃ¡Â»Â networkidle
  [5]  Navigate    : click menu VÃ„Æ’n bÃ¡ÂºÂ£n Ã„â€˜Ã¡ÂºÂ¿n, chÃ¡Â»Â DataTable render
  [6]  Scrape      : phÃƒÂ¢n trang, extract dÃ¡Â»Â¯ liÃ¡Â»â€¡u, export Excel
  [7]  Confirm     : hÃ¡Â»Âi ngÃ†Â°Ã¡Â»Âi dÃƒÂ¹ng cÃƒÂ³ muÃ¡Â»â€˜n tÃ¡ÂºÂ£i file khÃƒÂ´ng (Tkinter popup)
  [8]  Download    : vÃ¡Â»â€ºi mÃ¡Â»â€”i vÃ„Æ’n bÃ¡ÂºÂ£n Ã¢â€ â€™ tÃƒÂ¬m dÃƒÂ²ng Ã¢â€ â€™ mÃ¡Â»Å¸ popup Ã¢â€ â€™ tÃ¡ÂºÂ£i file
  [9]  Post-process: move file, ghi Excel kÃ¡ÂºÂ¿t quÃ¡ÂºÂ£, save checkpoint

KIÃ¡ÂºÂ¾N TRÃƒÅ¡C TÃ¡ÂºÂ¦NG BROWSER (ÃƒÂ¡p dÃ¡Â»Â¥ng trong toÃƒÂ n file)
Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
  TÃ¡ÂºÂ§ng 1 Ã‚Â· Network   : route() chÃ¡ÂºÂ·n resource thÃ¡Â»Â«a, wait_for_load_state
  TÃ¡ÂºÂ§ng 2 Ã‚Â· DOM/Render: locator, CSS selector, dblclick, scroll
  TÃ¡ÂºÂ§ng 3 Ã‚Â· JS Runtime: evaluate() Ã¢â‚¬â€ 1 round-trip thay N locator calls;
                        jQuery keyup event thay fill() native
  TÃ¡ÂºÂ§ng 4 Ã‚Â· Download  : page.on("download") + asyncio.Event Ã¢â‚¬â€ event-driven
                        thay expect_download(timeout=cÃ¡Â»Â©ng)
  TÃ¡ÂºÂ§ng 5 Ã‚Â· File Sys  : os, shutil Ã¢â‚¬â€ sau khi download hoÃƒÂ n tÃ¡ÂºÂ¥t

CHÃ¡Â»ÂNG DOWNLOAD TRÃƒâ„¢NG LÃ¡ÂºÂ¶P Ã¢â‚¬â€ 3 LÃ¡Â»Å¡P BÃ¡ÂºÂ¢O VÃ¡Â»â€
Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
  LÃ¡Â»â€ºp A Ã‚Â· Checkpoint : processed_ids lÃ†Â°u JSON dÃ†Â°Ã¡Â»â€ºi dÃ¡ÂºÂ¡ng set, O(1) lookup
  LÃ¡Â»â€ºp B Ã‚Â· Excel flag : cÃ¡Â»â„¢t "ChÃ¡Â»Ân tÃ¡ÂºÂ£i file" = "Ã¢ËœÂ" Ã¢â€ â€™ skip tÃ†Â°Ã¡Â»Âng minh
  LÃ¡Â»â€ºp C Ã‚Â· File exist : trÃ†Â°Ã¡Â»â€ºc khi move, kiÃ¡Â»Æ’m tra file Ã„â€˜ÃƒÂ­ch Ã„â€˜ÃƒÂ£ tÃ¡Â»â€œn tÃ¡ÂºÂ¡i
                        nÃ¡ÂºÂ¿u cÃƒÂ³ Ã¢â€ â€™ Ã„â€˜Ã¡Â»â€¢i tÃƒÂªn thÃƒÂªm _(1), _(2)... thay vÃƒÂ¬ ghi Ã„â€˜ÃƒÂ¨

SELF-CHECK (Ruff + Black) Ã¢â‚¬â€ TÃ¡Â»Â° Ã„ÂÃ¡Â»ËœNG KHI KHÃ¡Â»Å¾I Ã„ÂÃ¡Â»ËœNG
Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
  Khi file Ã„â€˜Ã†Â°Ã¡Â»Â£c chÃ¡ÂºÂ¡y, _self_check() tÃ¡Â»Â± Ã„â€˜Ã¡Â»â„¢ng:
    Ã‚Â· ChÃ¡ÂºÂ¡y Black --check Ã„â€˜Ã¡Â»Æ’ phÃƒÂ¡t hiÃ¡Â»â€¡n code chÃ†Â°a format
    Ã‚Â· ChÃ¡ÂºÂ¡y Ruff check Ã„â€˜Ã¡Â»Æ’ phÃƒÂ¡t hiÃ¡Â»â€¡n lint violations
  KÃ¡ÂºÂ¿t quÃ¡ÂºÂ£ in ra log Ã¢â‚¬â€ KHÃƒâ€NG block chÃ†Â°Ã†Â¡ng trÃƒÂ¬nh (warn only).
  Ã„ÂÃ¡Â»Æ’ auto-fix: python daily_task_vb.py --fix
"""

# Ã¢â€â‚¬Ã¢â€â‚¬ Stdlib Ã¢â‚¬â€ tÃ¡ÂºÂ¥t cÃ¡ÂºÂ£ import Ã¡Â»Å¸ Ã„â€˜ÃƒÂ¢y, KHÃƒâ€NG import trong function hay loop Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
import asyncio
import builtins
import hashlib
import glob
import json
import logging
import math
import os
import re
import signal
import shutil
import subprocess
import sys
import threading
import time
import unicodedata
from datetime import datetime, timedelta
from typing import Optional
from urllib.parse import parse_qs, unquote, urljoin, urlparse

os.environ.setdefault(
    "PLAYWRIGHT_BROWSERS_PATH",
    os.path.join(os.path.dirname(os.path.abspath(__file__)), ".ms-playwright"),
)

# Ã¢â€â‚¬Ã¢â€â‚¬ Third-party Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
import pandas as pd
from playwright.async_api import Download, Page, async_playwright

try:
    import pypdf  # type: ignore
except Exception:  # pragma: no cover - optional dependency
    pypdf = None

try:
    from docx import Document as DocxDocument  # type: ignore
except Exception:  # pragma: no cover - optional dependency
    DocxDocument = None

from agency_normalization import agency_abbr_for_rules as shared_agency_abbr_for_rules
from agency_normalization import canonical_agency_from_symbol as shared_canonical_agency_from_symbol
from agency_normalization import resolve_agency_name as shared_resolve_agency_name


# Ã¢â€â‚¬Ã¢â€â‚¬ Adaptive Profiling (Telemetry thÃƒÂ´ng minh) Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
class AdaptiveTiming:
    """LÃ†Â°u trÃ¡Â»Â¯ thÃƒÂ³i quen cÃ¡Â»Â§a portal vÃƒÂ  Ã„â€˜iÃ¡Â»Âu chÃ¡Â»â€°nh Sleep hÃ¡Â»Â£p lÃƒÂ½ Ã„â€˜Ã¡Â»Æ’ trÃƒÂ¡nh trÃ†Â°Ã¡Â»Â£t mÃ¡Â»â€˜c"""

    def __init__(self, work_dir: str):
        self.filepath = os.path.join(work_dir, "adaptive_timing.json")
        self.history = {}
        if os.path.exists(self.filepath):
            try:
                with open(self.filepath, "r", encoding="utf-8") as f:
                    self.history = json.load(f)
            except Exception:
                pass

    def get_wait(self, stage: str, default: float) -> float:
        """LÃ¡ÂºÂ¥y sÃ¡Â»â€˜ giÃƒÂ¢y an toÃƒÂ n dÃ¡Â»Â±a vÃƒÂ o cÃƒÂ¡c lÃ¡ÂºÂ§n chÃ¡ÂºÂ¡y trÃ†Â°Ã¡Â»â€ºc, cÃ¡Â»â„¢ng thÃƒÂªm 50% buffer"""
        records = self.history.get(stage, [])
        if not records:
            return default
        # LÃ¡Â»Âc bÃ¡Â»Â giÃƒÂ¡ trÃ¡Â»â€¹ bÃ¡ÂºÂ¥t thÃ†Â°Ã¡Â»Âng (nÃ¡ÂºÂ¿u Ã„â€˜Ã¡Â»Â§ dÃƒÂ i)
        valid = sorted(records)[1:-1] if len(records) >= 3 else records
        avg = sum(valid) / len(valid)
        # Slower but perfect (CÃ¡Â»â„¢ng thÃƒÂªm 50% buffer + 2s base an toÃƒÂ n)
        calculated_wait = round((avg * 1.5) + 2.0, 1)
        # GiÃ¡Â»â€ºi hÃ¡ÂºÂ¡n min max Ã„â€˜Ã¡Â»Æ’ trÃƒÂ¡nh quÃƒÂ¡ nhanh hoÃ¡ÂºÂ·c quÃƒÂ¡ chÃ¡ÂºÂ­m
        final_wait = max(3.0, min(calculated_wait, 30.0))
        return final_wait

    def record(self, stage: str, duration: float):
        if stage not in self.history:
            self.history[stage] = []
        self.history[stage].append(duration)
        self.history[stage] = self.history[stage][-10:]  # LÃ†Â°u 10 mÃ¡ÂºÂ«u gÃ¡ÂºÂ§n nhÃ¡ÂºÂ¥t
        try:
            with open(self.filepath, "w", encoding="utf-8") as f:
                json.dump(self.history, f)
        except Exception:
            pass


# Ã¢â€â‚¬Ã¢â€â‚¬ Local utils Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
from utils import (  # noqa: E402
    STCSoftStopRequested,
    STCMiniProgress,
    export_to_excel_with_filters,
    extract_data_from_table,
    force_click_4_layer,
    infer_document_form_from_record,
    is_checkbox_checked,
    get_global_output_path,
    lean_raw_value,
    load_checkpoint,
    load_config,
    logger,
    notify_user,
    normalize_checkbox_display,
    _preferred_ui_font_family,
    read_excel_sheet_with_header_scan,
    resolve_config_path,
    save_checkpoint,
    set_global_output_path,
    update_status_context,
)

_RUNTIME_RULES_FILENAMES = ("runtime_rules.txt", "runtime_rules.jsonc")
_RUNTIME_RULES_CACHE = None
_BROWSER_MINIMIZE_THROTTLE_SEC = 2.0
_BROWSER_PASSIVE_GUARD_POLL_SEC = 0.25
_BROWSER_PASSIVE_GUARD_ARM_SEC = 6.0
_DEFAULT_RUNTIME_RULES = {
    "excel_output": {
        "base_name_template": "{TodayDDMMYY}.vb den cho xu ly",
        "collision_suffix_template": "_({index})",
        "discovery_glob": "*vb den cho xu ly*.xlsx",
        "base_name_max_len": 110,
    },
    "output_layout": {
        "output_root_path": "",
        "excel_log_folder_template": "DS ho so can xu ly",
        "download_root_folder_template": "VBDEN_{YearYY}",
        "legacy_year_folder_template": "",
    },
    "download_naming": {
        "folder_template": "{Symbol}_{SoDen}_{DayMonth}",
        "file_template": "{Symbol}_{FileTitle}",
        "folder_max_len": 70,
        "file_max_len": 220,
        "trimmed_title_max_words": 5,
        "trimmed_title_max_len": 35,
        "file_title_max_words": 16,
        "file_title_max_len": 140,
        "symbol_max_len": 80,
        "so_den_max_len": 12,
        "agency_file_max_len": 100,
        "agency_folder_max_len": 80,
        "compact_folder_max_len": 36,
        "compact_file_max_len": 24,
        "compact_symbol_max_len": 26,
        "ultra_compact_root_name": "__short",
    },
    "excel_format": {
        "baseline_column": "trích yếu",
        "data_font_size": 9,
        "header_font_size": 10,
        "tracelog_font_size": 9,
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
    },
    "excel_colors": {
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
    },
    "date_scope": {
        "anchor_date": "today",
        "default_window_days": 0,
        "allowed_window_days": [3, 5, 7, 15, 30],
        "sort_ngay_den_desc": True,
        "stop_when_sorted_older": True,
    },
    "scrape_export_mode": {
        # continue (default): ghi tiep vao file Excel moi nhat (neu co)
        # new_file          : tao file moi nhu flow hien tai
        # rewrite           : xoa tat ca file excel cu roi ghi lai tu dau
        "default_mode": "continue",
    },
    "skip_logic": {
        "skip_download_when_user_unchecked": True,
        "skip_download_when_processed_id_exists": True,
        "skip_download_when_master_excel_marks_downloaded": True,
        "skip_scrape_when_signature_exists_in_master_excel": True,
        "skip_scrape_when_signature_exists_in_current_session": True,
        "skip_scrape_when_same_so_den_and_symbol_exists_in_current_session": True,
    },
    "download_scope_override": {
        "forced_record_ids": [],
        "forced_symbols": [],
    },
    "parallel_download": {
        "enabled": True,
        "only_continue_mode": True,
        "require_existing_excel": True,
        "min_tabs": 3,
        "max_tabs": 5,
        "latency_fast_p75_s": 1.8,
        "latency_medium_p75_s": 3.2,
        "latency_slow_p75_s": 4.6,
        "stagger_open_ms": 250,
        "prefetch_ready_timeout_ms_base": 4500,
        "prefetch_ready_timeout_ms_fast": 3500,
        "prefetch_ready_timeout_ms_slow": 8000,
        "prefetch_ready_stable_hits": 2,
        "prefetch_ready_poll_ms": 250,
    },
    "ui_behavior": {
# popup_mode:
# - auto         : interactive khi chay thu cong, passive khi --detached
# - interactive  : hien popup binh thuong
# - passive      : chi hien popup lua chon khong-steal-focus, popup thong bao van ghi log
# - auto_default : KHONG mo popup, tu dong chon default + ghi log
# - log_only     : KHONG mo popup thong bao, chi ghi log
        "popup_mode": "auto",
    },
}


class _RuleFormatDict(dict):
    def __missing__(self, key):
        return ""


def _runtime_rules_path() -> str:
    root = os.path.dirname(os.path.abspath(__file__))
    candidates = [os.path.join(root, name) for name in _RUNTIME_RULES_FILENAMES]
    for path in candidates:
        if os.path.exists(path):
            return path
    return candidates[0]


def _ensure_runtime_rules_path() -> str:
    root = os.path.dirname(os.path.abspath(__file__))
    txt_path = os.path.join(root, "runtime_rules.txt")
    jsonc_path = os.path.join(root, "runtime_rules.jsonc")
    if os.path.exists(txt_path):
        return txt_path
    if os.path.exists(jsonc_path):
        try:
            shutil.copy2(jsonc_path, txt_path)
            notify_user(
                f"[Rules] Da tao runtime_rules.txt tu cau hinh cu: {txt_path}",
                "INFO",
            )
            return txt_path
        except Exception as exc:
            logger.warning("[Rules] Could not copy runtime_rules.jsonc to txt: %s", exc)
            return jsonc_path
    with open(txt_path, "w", encoding="utf-8") as f:
        f.write(_runtime_rules_template_text())
    notify_user(f"[Rules] Da tao file tuy chinh: {txt_path}", "INFO")
    return txt_path


def _runtime_rules_template_text() -> str:
    return """{
  // RUNTIME RULES - FILE NAY DUNG DE TUY CHINH NHANH MA KHONG SUA CODE LOI
  //
  // HUONG DAN AN TOAN:
  // 1. Chi sua gia tri ben phai dau :
  // 2. Giu nguyen cap ngoac nhon {Token} neu muon bot tu thay gia tri dong
  // 3. KHONG dung ky tu cam cua Windows trong ten file: < > : " / \\ | ? *
  // 4. KHONG them dau phay o phan tu cuoi cung cua object
  // 5. Neu file bi loi format JSONC, bot se fallback ve default an toan
  //
  // COMMAND / EDIT GUIDE LINE:
  // - Chuoi text/path/template phai nam trong dau kep: "DS ho so can xu ly"
  // - Token dong phai nam trong ngoac nhon va van o trong dau kep: "VBDEN_{YearYY}"
  // - Neu khong muon dung gia tri nao, de chuoi rong: ""
  // - So thi KHONG dat dau kep: "data_font_size": 9
  // - true/false thi viet chu thuong va KHONG dat dau kep: "stop_when_sorted_older": true
  // - Danh sach thi dung ngoac vuong: "allowed_window_days": [3, 5, 7, 15, 30]
  // - Mau sac dung HEX 6 ky tu trong dau kep: "mapped_border": "000000"
  // - Duong dan Windows nen dung dau / hoac viet \\ thanh \\\\: "D:/STC/VBSTC_PORTAL"
  // - Moi dong trong object can dau phay, tru dong cuoi cung cua object thi KHONG co dau phay.
  //
  // VI DU SUA NHANH:
  // - Doi thu muc Excel/log: "excel_log_folder_template": "DS ho so can xu ly"
  // - Doi thu muc download: "download_root_folder_template": "VBDEN_{YearYY}"
  // - Bo tang nam 2026: "legacy_year_folder_template": ""
  // - Bat/tat skip trung: "skip_scrape_when_signature_exists_in_master_excel": true
  // - Doi ngay moc filter: "anchor_date": "2026-05-02" hoac "anchor_date": "today"
  //
  // TOKEN HO TRO CHO TEN FILE / THU MUC:
  // {TodayDDMMYY}    -> 29.04.26
  // {TodayYYYYMMDD} -> 2026-04-29
  // {YearYYYY}      -> 2026
  // {YearYY}        -> 26
  // {PortalSlug}    -> portal_moi_stc
  // {PortalName}    -> Portal Moi-stc
  // {PortalFlowSlug}   -> new_portal / old_portal
  // {PortalFlowLabel}  -> NEW PORTAL / OLD PORTAL
  // {PortalFlowFolder} -> NEW_PORTAL / OLD_PORTAL
  // {TaskSlug}      -> vb_den_cho_xu_ly
  // {RecordID}      -> 26.4.29.VBDEN
  // {SoDen}         -> so den da duoc lam sach cho ten file
  // {Symbol}        -> ky hieu da duoc lam sach
  // {TrimmedTitle}  -> trich yeu da rut gon
  // {Agency}        -> co quan ban hanh da duoc lam sach
  // {AgencyAbbr}    -> viet tat co quan ban hanh
  // {DayMonth}      -> dd.mm lay tu Ngay den, fallback Record_ID neu thieu
  // {Form}          -> hinh thuc van ban
  //
  // GOI Y:
  // - discovery_glob chi nen match file Excel cua task nay, tranh quet nham file khac
  // - Bot tu dong tach rieng luong OLD/NEW PORTAL cho checkpoint, Excel va download folder.
  // - Neu base_name_template chua co token portal, bot van tu gan suffix OLD PORTAL / NEW PORTAL.
  // - file_template khong can them extension; bot tu giu .pdf/.zip/.rar thuc te
  // - true = bat skip, false = tat skip de bot van di tiep item trung

  "excel_output": {
    // TEN FILE EXCEL:
    // - Cac truong *_template la chuoi nen phai dat trong dau kep.
    // - Co the chen token nhu {TodayDDMMYY}, {PortalFlowLabel}; giu nguyen ngoac nhon.
    // - base_name_max_len la so nen khong dat dau kep.
    "base_name_template": "{TodayDDMMYY}.vb den cho xu ly",
    "collision_suffix_template": "_({index})",
    "discovery_glob": "*vb den cho xu ly*.xlsx",
    "base_name_max_len": 110
  },

  "output_layout": {
    // Cau truc output duoi moi portal branch (VD: NEW_PORTAL).
    // output_root_path: de "" neu muon dung config.json/popup hien tai.
    // Neu muon khoa output vao mot duong dan co dinh, dien duong dan day du vao day.
    "output_root_path": "",
    // excel_log_folder_template: noi luu file Excel + log sau scrape/export.
    // download_root_folder_template: root chua cac file tai ve; co the doi ten ma khong doi code.
    // legacy_year_folder_template: de "" neu muon bo tang nam 2026. Neu can quay lai cau truc cu, dat "{YearYYYY}".
    "excel_log_folder_template": "DS ho so can xu ly",
    "download_root_folder_template": "VBDEN_{YearYY}",
    "legacy_year_folder_template": ""
  },

  "processed_sheet_logic": {
    // strict_processed_only = true:
    // - CHI chuyen sang sheet VB_da_xu_ly khi co dau hieu xu ly nghiep vu that
    //   (ly do ket thuc, Tra lai VB, Chuyen xu ly).
    // allow_missing_move = true:
    // - Cho phep chuyen sang VB_da_xu_ly neu ho so bien mat khoi portal lien tiep N lan scrape.
    // - Co che nay chi co hieu luc khi strict_processed_only = false.
    "strict_processed_only": true,
    "allow_missing_move": false,
    "missing_move_threshold_runs": 3
  },

  "download_naming": {
    // TEN THU MUC / FILE DOWNLOAD:
    // - folder_template va file_template la chuoi template trong dau kep.
    // - KHONG them .pdf/.zip vao file_template; bot tu giu extension that.
    // - Cac gia tri *_max_len va *_max_words la so, khong dat dau kep.
    // - Ten file canonical mac dinh: so ky hieu_noi_dung_trich_yeu.
    "folder_template": "{Symbol}_{SoDen}_{DayMonth}",
    "file_template": "{Symbol}_{FileTitle}",
    "folder_max_len": 70,
    "file_max_len": 220,
    "trimmed_title_max_words": 5,
    "trimmed_title_max_len": 35,
    "file_title_max_words": 16,
    "file_title_max_len": 140,
    "symbol_max_len": 80,
    "so_den_max_len": 12,
    "agency_file_max_len": 100
  },

  "excel_format": {
    // baseline_column la cot dung lam moc tinh chieu cao row sau khi wrap text.
    // Bot ton trong width/format user da sua, nhung van tinh lai row height de tranh mat chu.
    "baseline_column": "trích yếu",
    "data_font_size": 9,
    "header_font_size": 10,
    "tracelog_font_size": 9,
    "min_row_height": 18,
    "max_row_height": 120,
    "row_height_per_line": 13.5,
    "row_extra_padding": 4,
    "baseline_chars_per_width_unit": 1.12,
    // Cac cot phu duoc tinh them khi autofit row. De [] de tracelog khong keo cao dong; doc full bang comment khi hover.
    "row_autofit_extra_columns": [],
    "autofit_rows_after_user_format": true,
    "preserve_user_column_widths": true,
    // STT khong quan trong nen de sat; tracelog/file download de rong de nguoi dung de thao tac.
    "stt_auto_fit_tight": true,
    "stt_min_width": 4,
    "stt_max_width": 7,
    "tracelog_column_width": 18,
    "download_column_width": 26
  },

  "excel_colors": {
    // MAU SAC EXCEL / REPORT:
    // Dung ma HEX 6 ky tu, co the co hoac khong co dau #.
    // Cac mau nay chi anh huong file Excel tool sinh ra, khong doi logic scrape.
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
    "report_card_value_font": "1B3A4B"
  },

  "date_scope": {
    // anchor_date la ngay moc de tinh lui: "today" hoac "YYYY-MM-DD".
    // Format ngay khuyen nghi: YYYY-MM-DD, vi du "2026-04-30".
    // default_window_days = 0 nghia la mac dinh quet het/download het.
    // Cac lua chon popup ho tro: 0, 3, 5, 7, 15, 30.
    // Vi du anchor_date=2026-04-30 va chon 3 ngay => lay 2026-04-28..2026-04-30.
    // CLI test nhanh: --date-scope-days=3 --date-anchor=2026-04-30.
    "anchor_date": "today",
    "default_window_days": 0,
    "allowed_window_days": [3, 5, 7, 15, 30],
    "sort_ngay_den_desc": true,
    "stop_when_sorted_older": true
  },

  "skip_logic": {
    // LOGIC SKIP/TRUNG/TAI LAI:
    // - true = bat rule skip, false = tat rule skip.
    // - Gia tri true/false khong dat trong dau kep.
    // - Neu user xoa tracelog/file download trong Excel, bot se xem nhu can tai lai file.
    "skip_download_when_user_unchecked": true,
    "skip_download_when_processed_id_exists": true,
    "skip_download_when_master_excel_marks_downloaded": true,
    "skip_scrape_when_signature_exists_in_master_excel": true,
    "skip_scrape_when_signature_exists_in_current_session": true,
    "skip_scrape_when_same_so_den_and_symbol_exists_in_current_session": true
  }
}
"""


def _safe_int(value: object, default: int = 0) -> int:
    try:
        if value is None:
            return default
        return int(value)
    except Exception:
        return default


def _safe_bool(value: object, default: bool = False) -> bool:
    if isinstance(value, bool):
        return value
    if value is None:
        return default
    text = str(value).strip().lower()
    if text in {"1", "true", "yes", "y", "on"}:
        return True
    if text in {"0", "false", "no", "n", "off"}:
        return False
    return default


def _strip_jsonc_comments(text: str) -> str:
    result = []
    in_string = False
    in_line_comment = False
    in_block_comment = False
    escape = False
    i = 0
    while i < len(text):
        ch = text[i]
        nxt = text[i + 1] if i + 1 < len(text) else ""
        if in_line_comment:
            if ch == "\n":
                in_line_comment = False
                result.append(ch)
            i += 1
            continue
        if in_block_comment:
            if ch == "*" and nxt == "/":
                in_block_comment = False
                i += 2
                continue
            if ch == "\n":
                result.append(ch)
            i += 1
            continue
        if in_string:
            result.append(ch)
            if escape:
                escape = False
            elif ch == "\\":
                escape = True
            elif ch == '"':
                in_string = False
            i += 1
            continue
        if ch == '"':
            in_string = True
            result.append(ch)
            i += 1
            continue
        if ch == "/" and nxt == "/":
            in_line_comment = True
            i += 2
            continue
        if ch == "/" and nxt == "*":
            in_block_comment = True
            i += 2
            continue
        result.append(ch)
        i += 1
    return "".join(result)


def _merge_rule_dict(base: dict, override: dict) -> dict:
    for key, value in (override or {}).items():
        if isinstance(value, dict) and isinstance(base.get(key), dict):
            _merge_rule_dict(base[key], value)
        else:
            base[key] = value
    return base


def _load_runtime_rules(force_reload: bool = False) -> dict:
    global _RUNTIME_RULES_CACHE
    if _RUNTIME_RULES_CACHE is not None and not force_reload:
        return _RUNTIME_RULES_CACHE

    rules_path = _ensure_runtime_rules_path()

    merged = json.loads(json.dumps(_DEFAULT_RUNTIME_RULES, ensure_ascii=False))
    try:
        with open(rules_path, "r", encoding="utf-8") as f:
            raw_text = f.read()
        payload = _strip_jsonc_comments(raw_text).strip() or "{}"
        user_rules = json.loads(payload)
        if isinstance(user_rules, dict):
            merged = _merge_rule_dict(merged, user_rules)
    except Exception as exc:
        logger.warning("[Rules] Failed to load runtime rules: %s", exc)
        notify_user(
            f"[Rules] Loi doc {os.path.basename(rules_path)}, dung default an toan: {exc}",
            "WARNING",
        )

    _RUNTIME_RULES_CACHE = merged
    return merged


def _runtime_slug(raw: object, max_len: int = 60) -> str:
    text = unicodedata.normalize("NFKD", str(raw or "")).strip().lower()
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = re.sub(r"[^a-z0-9]+", "_", text)
    text = text.strip("_")
    return text[:max_len] or "default"


def _portal_flow_slug(portal_info: Optional[dict]) -> str:
    if not isinstance(portal_info, dict):
        return ""
    return "new_portal" if _portal_download_strategy(portal_info) == "new_portal" else "old_portal"


def _portal_flow_label(portal_info: Optional[dict]) -> str:
    slug = _portal_flow_slug(portal_info)
    if not slug:
        return ""
    return "NEW PORTAL" if slug == "new_portal" else "OLD PORTAL"


def _portal_flow_folder(portal_info: Optional[dict]) -> str:
    label = _portal_flow_label(portal_info)
    return label.replace(" ", "_") if label else ""


def _portalize_file_path(path: str, portal_info: Optional[dict]) -> str:
    slug = _portal_flow_slug(portal_info)
    if not slug:
        return path
    folder = os.path.dirname(path)
    stem, ext = os.path.splitext(os.path.basename(path))
    return os.path.join(folder, f"{stem}_{slug}{ext}")


def _agency_abbr_for_rules(name: object) -> str:
    return shared_agency_abbr_for_rules(name)


def _build_runtime_rule_tokens(
    *,
    row: dict | None = None,
    symbol: object = "",
    portal: dict | None = None,
    now: datetime | None = None,
    title_max_words: int = 5,
    title_max_len: int = 35,
    file_title_max_words: int = 16,
    file_title_max_len: int = 140,
    symbol_max_len: int = 80,
    so_den_max_len: int = 12,
    agency_max_len: int = 100,
) -> dict:
    row = row or {}
    now = now or datetime.now()
    record_id = str(row.get("Record_ID") or row.get("record_id") or "").strip()
    resolved_symbol = symbol or row.get("so_ky_hieu_col") or row.get("so_ky_hieu") or ""
    raw_agency = (
        row.get("don_vi_ban_hanh_col")
        or row.get("don_vi_ban_hanh")
        or row.get("C? quan ban h?nh")
        or ""
    )
    agency = _resolved_download_agency_name(raw_agency, resolved_symbol)
    form = infer_document_form_from_record(row) or row.get("hinh_thuc_col", "")
    portal_name = ""
    if isinstance(portal, dict):
        portal_name = str(portal.get("name") or portal.get("url") or "").strip()

    return {
        "TodayDDMMYY": now.strftime("%d.%m.%y"),
        "TodayYYYYMMDD": now.strftime("%Y-%m-%d"),
        "YearYYYY": now.strftime("%Y"),
        "YearYY": now.strftime("%y"),
        "PortalSlug": _runtime_slug(portal_name or "portal"),
        "PortalName": _safe_filename(portal_name, max_len=60),
        "PortalFlowSlug": _portal_flow_slug(portal),
        "PortalFlowLabel": _portal_flow_label(portal),
        "PortalFlowFolder": _portal_flow_folder(portal),
        "TaskSlug": "vb_den_cho_xu_ly",
        "RecordID": _safe_filename(record_id, max_len=60),
        "SoDen": _safe_filename(row.get("so_den", ""), max_len=so_den_max_len),
        "Symbol": _safe_symbol_component(resolved_symbol, max_len=symbol_max_len),
        "TrimmedTitle": _short_name_piece(
            row.get("trich_yeu_col", ""),
            max_words=title_max_words,
            max_len=title_max_len,
        ),
        "FileTitle": _short_name_piece(
            row.get("trich_yeu_col", ""),
            max_words=file_title_max_words,
            max_len=file_title_max_len,
        ),
        "Agency": _safe_filename(agency, max_len=agency_max_len),
        "AgencyAbbr": _safe_filename(_agency_abbr_for_rules(agency), max_len=40),
        "DayMonth": _row_day_month(row, record_id),
        "Form": _safe_filename(form, max_len=30),
    }


def _render_runtime_name_template(
    template: object,
    tokens: dict,
    *,
    max_len: int,
    fallback: str,
) -> str:
    raw_template = str(template or "").strip() or fallback
    try:
        rendered = raw_template.format_map(_RuleFormatDict(tokens))
    except Exception:
        rendered = raw_template
    rendered = re.sub(r"\s+", " ", rendered).strip()
    rendered = re.sub(r"[_-]{2,}", "_", rendered)
    rendered = rendered.strip(" ._-")
    rendered = _safe_filename(rendered, max_len=max_len)
    return rendered or fallback


def _render_runtime_folder_template(
    template: object,
    tokens: dict,
    *,
    max_len: int = 120,
    fallback: str,
) -> str:
    """Render one configurable folder name and keep it safe for Windows."""
    return _render_runtime_name_template(
        template,
        tokens,
        max_len=max_len,
        fallback=fallback,
    )


def _render_runtime_path_template(template: object, tokens: dict) -> str:
    """Render a configurable path template without filename sanitizing."""
    text = str(template or "").strip()
    if not text:
        return ""
    try:
        return text.format_map(_RuleFormatDict(tokens))
    except Exception as exc:
        logger.debug("[Rules] Failed to render path template %r: %s", template, exc)
        return text


def _build_excel_base_name(*, portal: dict | None = None, now: datetime | None = None) -> str:
    rules = _load_runtime_rules().get("excel_output", {})
    tokens = _build_runtime_rule_tokens(portal=portal, now=now)
    fallback = f"{tokens['TodayDDMMYY']}.vb den cho xu ly"
    base_name = _render_runtime_name_template(
        rules.get("base_name_template"),
        tokens,
        max_len=max(32, _safe_int(rules.get("base_name_max_len"), 110)),
        fallback=fallback,
    )
    portal_suffix = str(tokens.get("PortalFlowLabel", "") or "").strip()
    if portal_suffix and _normalize(portal_suffix) not in _normalize(base_name):
        max_len = max(32, _safe_int(rules.get("base_name_max_len"), 110))
        base_name = _safe_filename(f"{base_name} {portal_suffix}", max_len=max_len)
    return base_name or fallback


def _build_excel_collision_suffix(index: int) -> str:
    if index <= 0:
        return ""
    rules = _load_runtime_rules().get("excel_output", {})
    template = str(rules.get("collision_suffix_template") or "_({index})")
    try:
        suffix = template.format_map(_RuleFormatDict({"index": index, "counter": index}))
    except Exception:
        suffix = f"_({index})"
    return suffix or f"_({index})"


def _excel_discovery_glob() -> str:
    rules = _load_runtime_rules().get("excel_output", {})
    pattern = str(rules.get("discovery_glob") or "").strip()
    return pattern or "*vb den cho xu ly*.xlsx"


def _mode_suffix(mode_number: int) -> str:
    if mode_number <= 0:
        return ""
    return f"_mode{mode_number}"


def _path_has_mode_suffix(file_path: str, mode_number: int) -> bool:
    name = os.path.basename(str(file_path or "")).lower()
    token = f"_mode{mode_number}"
    return bool(re.search(rf"{re.escape(token)}(?:[_\-.]|\(|$)", name))


def _discover_excel_files_by_mode(output_dir: str, mode_number: int | None = None) -> list[str]:
    files = sorted(
        [
            f
            for f in glob.glob(os.path.join(output_dir, _excel_discovery_glob()))
            if not f.endswith("_corrupted.xlsx") and not os.path.basename(f).startswith("~$")
        ],
        key=os.path.getmtime,
        reverse=True,
    )
    if mode_number is None:
        return files
    return [f for f in files if _path_has_mode_suffix(f, mode_number)]


def _allocate_mode_excel_name(
    output_dir: str, base_excel_name: str, mode_number: int, *, prefer_existing: bool = False
) -> tuple[str, str]:
    existing_mode_files = _discover_excel_files_by_mode(output_dir, mode_number)
    if prefer_existing and existing_mode_files:
        existing_path = existing_mode_files[0]
        return os.path.basename(existing_path), existing_path

    mode_base = _safe_filename(f"{base_excel_name}{_mode_suffix(mode_number)}", max_len=160)
    counter = 1
    while True:
        suffix = "" if counter == 1 else _build_excel_collision_suffix(counter - 1)
        excel_filename = f"{mode_base}{suffix}.xlsx"
        excel_path = os.path.join(output_dir, excel_filename)
        if not os.path.exists(excel_path):
            return excel_filename, excel_path
        counter += 1


def _allocate_mode_log_name(task_log_dir: str, excel_filename: str) -> tuple[str, str]:
    log_base_name = os.path.splitext(excel_filename)[0]
    log_counter = 1
    while True:
        log_suffix = "" if log_counter == 1 else _build_excel_collision_suffix(log_counter - 1)
        log_filename = f"{log_base_name}{log_suffix}.log"
        task_log_path = os.path.join(task_log_dir, log_filename)
        if not os.path.exists(task_log_path):
            return log_filename, task_log_path
        log_counter += 1


def _is_runtime_skip_enabled(key: str, default: bool = True) -> bool:
    rules = _load_runtime_rules().get("skip_logic", {})
    return _safe_bool(rules.get(key, default), default)


def _attach_run_log_file(log_path: str):
    """Mirror runtime logs into a per-run file next to the year bucket."""
    root_logger = logging.getLogger()
    handler = logging.FileHandler(log_path, mode="w", encoding="utf-8")
    handler.setLevel(logging.INFO)
    handler.setFormatter(logging.Formatter("%(asctime)s - %(levelname)s - %(message)s"))
    root_logger.addHandler(handler)
    return handler


def _detach_run_log_file(handler) -> None:
    if handler is None:
        return
    root_logger = logging.getLogger()
    try:
        root_logger.removeHandler(handler)
    except Exception:
        pass
    try:
        handler.close()
    except Exception:
        pass


def _safe_float(value: object, default: float = 0.0) -> float:
    try:
        if value is None:
            return default
        return float(value)
    except Exception:
        return default


def _runtime_page_limit(default: int = 0) -> int:
    """Optional short-run limiter for production validation, e.g. STC_MAX_PAGES=3."""
    for arg in sys.argv[1:]:
        if not isinstance(arg, str):
            continue
        if arg.startswith("--max-pages="):
            return max(0, _safe_int(arg.split("=", 1)[1], default))
        if arg == "--max-pages":
            return default
    return max(0, _safe_int(os.environ.get("STC_MAX_PAGES"), default))


def _runtime_download_limit(default: int = 0) -> int:
    """Optional limiter for live download validation, e.g. --max-downloads=3."""
    value = _cli_arg_value("--max-downloads", "--download-limit")
    if value is None:
        value = os.environ.get("STC_MAX_DOWNLOADS") or os.environ.get("STC_DOWNLOAD_LIMIT")
    return max(0, _safe_int(value, default))

def _runtime_auto_detached(default: bool = False) -> bool:
    """
    Control whether launcher auto-spawns a detached child process.
    Default is False to avoid uncontrolled background runs.
    """
    if "--detached" in sys.argv:
        return True
    if "--no-detached" in sys.argv or "--foreground" in sys.argv:
        return False
    cli_value = _cli_arg_value("--auto-detached", "--background")
    if cli_value is None:
        cli_value = os.environ.get("STC_AUTO_DETACHED")
    return _safe_bool(cli_value, default)


def _runtime_detached_live_monitor(default: bool = False) -> bool:
    """
    Detached live-monitor mode:
    - Keep browser visible (headed) for user follow-up.
    - Still rely on passive minimize/guard to avoid focus stealing.
    """
    if "--no-live-monitor" in sys.argv or "--watch-off" in sys.argv:
        return False
    if (
        "--live-monitor" in sys.argv
        or "--watch-passive" in sys.argv
        or "--detached-live-monitor" in sys.argv
    ):
        return True
    cli_value = _cli_arg_value("--live-monitor", "--watch-passive", "--detached-live-monitor")
    if cli_value is None:
        cli_value = os.environ.get("STC_DETACHED_LIVE_MONITOR")
    return _safe_bool(cli_value, default)


def _runtime_stop_all_on_error(default: bool = True) -> bool:
    """
    Fail-fast switch:
    - default: True (stop whole task when any download error occurs)
    - override via CLI: --stop-all-on-error=0/1, --fail-fast=0/1, --hard-stop-on-error=0/1
    - quick disable via CLI flag: --continue-on-error
    - override via env: STC_STOP_ALL_ON_ERROR
    """
    cli_value = _cli_arg_value(
        "--stop-all-on-error",
        "--fail-fast",
        "--hard-stop-on-error",
    )
    if "--continue-on-error" in sys.argv:
        return False
    if cli_value is None:
        cli_value = os.environ.get("STC_STOP_ALL_ON_ERROR")
    return _safe_bool(cli_value, default)


def _runtime_forced_download_record_ids() -> set[str]:
    rules = _load_runtime_rules().get("download_scope_override", {})
    values = rules.get("forced_record_ids", [])
    if not isinstance(values, list):
        return set()
    return {str(v).strip() for v in values if str(v or "").strip()}


def _runtime_forced_download_symbols() -> set[str]:
    rules = _load_runtime_rules().get("download_scope_override", {})
    values = rules.get("forced_symbols", [])
    if not isinstance(values, list):
        return set()
    return {_normalize(str(v).strip()) for v in values if str(v or "").strip()}


def _runtime_note_web_latency(latency_s: float) -> None:
    """Store recent page-load latency samples for adaptive retry decisions."""
    try:
        value = float(latency_s)
    except Exception:
        return
    if value <= 0:
        return
    try:
        samples = list(getattr(builtins, "stc_web_latency_samples", []) or [])
    except Exception:
        samples = []
    samples.append(value)
    samples = samples[-20:]
    setattr(builtins, "stc_web_latency_samples", samples)


def _runtime_web_latency_snapshot() -> dict:
    """Return lightweight latency stats from recent scrape pages."""
    try:
        samples = [float(x) for x in (getattr(builtins, "stc_web_latency_samples", []) or [])]
    except Exception:
        samples = []
    samples = [x for x in samples if x > 0]
    if not samples:
        return {"count": 0, "avg": 0.0, "p75": 0.0, "max": 0.0}
    ordered = sorted(samples)
    p75_idx = min(len(ordered) - 1, int(round((len(ordered) - 1) * 0.75)))
    return {
        "count": len(ordered),
        "avg": round(sum(ordered) / len(ordered), 3),
        "p75": round(ordered[p75_idx], 3),
        "max": round(ordered[-1], 3),
    }


def _parallel_download_rules() -> dict:
    rules = _load_runtime_rules().get("parallel_download", {})
    return rules if isinstance(rules, dict) else {}


def _parallel_prefetch_row_key(row: Optional[dict]) -> str:
    row = row or {}
    return (
        _coerce_excel_text(row.get("Record_ID", ""))
        or _coerce_excel_text(row.get("tridrecord", ""))
        or _coerce_excel_text(row.get("flyid", ""))
        or _download_restore_key(row)
        or _download_signature(row)
    )


def _parallel_prefetch_target_tabs() -> int:
    # Visible desktop browser must not open background tabs because Chromium may
    # steal focus when a middle-click/new-tab path is used.
    if not bool(getattr(builtins, "stc_browser_headless", False)):
        return 1
    rules = _parallel_download_rules()
    min_tabs = max(1, _safe_int(rules.get("min_tabs", 3), 3))
    max_tabs = max(min_tabs, _safe_int(rules.get("max_tabs", 5), 5))
    latency = _runtime_web_latency_snapshot()
    p75 = float(latency.get("p75", 0.0) or 0.0)
    count = int(latency.get("count", 0) or 0)
    fast_cutoff = max(0.8, float(rules.get("latency_fast_p75_s", 1.8) or 1.8))
    medium_cutoff = max(fast_cutoff, float(rules.get("latency_medium_p75_s", 3.2) or 3.2))
    slow_cutoff = max(medium_cutoff, float(rules.get("latency_slow_p75_s", 4.6) or 4.6))
    if count <= 0:
        return min_tabs
    if p75 <= fast_cutoff:
        return max_tabs
    if p75 <= medium_cutoff:
        return min(max_tabs, max(min_tabs, 4))
    if p75 <= slow_cutoff:
        return min_tabs
    return 1


def _parallel_prefetch_ready_timeout_ms() -> int:
    rules = _parallel_download_rules()
    latency = _runtime_web_latency_snapshot()
    p75 = float(latency.get("p75", 0.0) or 0.0)
    count = int(latency.get("count", 0) or 0)
    base_ms = max(2000, _safe_int(rules.get("prefetch_ready_timeout_ms_base", 4500), 4500))
    fast_ms = max(1500, _safe_int(rules.get("prefetch_ready_timeout_ms_fast", 3500), 3500))
    slow_ms = max(base_ms, _safe_int(rules.get("prefetch_ready_timeout_ms_slow", 8000), 8000))
    fast_cutoff = max(0.8, float(rules.get("latency_fast_p75_s", 1.8) or 1.8))
    slow_cutoff = max(fast_cutoff, float(rules.get("latency_slow_p75_s", 4.6) or 4.6))
    if count <= 0:
        return base_ms
    if p75 <= fast_cutoff:
        return fast_ms
    if p75 >= slow_cutoff:
        return slow_ms
    span = max(0.1, slow_cutoff - fast_cutoff)
    ratio = min(1.0, max(0.0, (p75 - fast_cutoff) / span))
    return int(round(fast_ms + ((slow_ms - fast_ms) * ratio)))


async def _stabilize_prefetched_detail_tab(
    popup_scope,
    detail_page: Page,
    *,
    row: Optional[dict] = None,
    allow_match_guard: bool = True,
) -> tuple[bool, str]:
    rules = _parallel_download_rules()
    stable_hits_needed = max(1, _safe_int(rules.get("prefetch_ready_stable_hits", 2), 2))
    poll_ms = max(120, _safe_int(rules.get("prefetch_ready_poll_ms", 250), 250))
    timeout_ms = _parallel_prefetch_ready_timeout_ms()
    deadline = time.monotonic() + (timeout_ms / 1000.0)
    stable_hits = 0
    last_signal = ""
    ready_mode = ""
    while time.monotonic() < deadline:
        if not _browser_alive(detail_page):
            return False, "prefetch tab closed during stabilize"
        signal = await _wait_for_detail_or_download_ready(
            popup_scope,
            detail_page,
            timeout_ms=min(1200, max(500, poll_ms * 2)),
        )
        last_signal = str(signal or "")
        popup_scope = await _resolve_detail_scope(detail_page)
        download_ready = await _wait_for_popup_download_ready(
            popup_scope,
            detail_page,
            timeout_ms=min(1800, max(700, poll_ms * 4)),
            download_strategy="new_portal",
        )
        if allow_match_guard and isinstance(row, dict):
            matched, _match_msg = await _popup_matches_row(
                popup_scope,
                row,
                actual_page=detail_page,
                download_strategy="new_portal",
            )
        else:
            matched = True
        if matched and (download_ready or last_signal in {"dialog", "download"}):
            stable_hits += 1
            ready_mode = "download_ready" if download_ready else (last_signal or "dialog")
            if stable_hits >= stable_hits_needed:
                return True, ready_mode
        else:
            stable_hits = 0
        await asyncio.sleep(poll_ms / 1000.0)
    return False, f"prefetch stabilize timeout ({timeout_ms}ms) signal={last_signal or 'none'}"


async def _close_prefetched_detail_payload(payload: Optional[dict]) -> None:
    if not isinstance(payload, dict):
        return
    page = payload.get("detail_page")
    if page is not None and _browser_alive(page):
        try:
            await page.close()
        except Exception:
            pass


class _HardStopAllError(RuntimeError):
    """Raised when fail-fast mode requests immediate shutdown of this run."""


async def _wait_for_cloud_sync_stability(
    path_or_paths,
    cloud_cfg: dict,
    *,
    delay_sec: float = 0.0,
    label: str = "",
) -> None:
    if not isinstance(cloud_cfg, dict) or not cloud_cfg.get("enabled"):
        return

    try:
        if delay_sec > 0:
            await asyncio.sleep(delay_sec)

        verify_timeout = _safe_float(cloud_cfg.get("verify_timeout_sec"), 0.0)
        if verify_timeout <= 0:
            return

        if isinstance(path_or_paths, (str, os.PathLike)):
            paths = [os.fspath(path_or_paths)]
        else:
            paths = [os.fspath(p) for p in (path_or_paths or []) if p]

        paths = [os.path.abspath(p) for p in paths if str(p).strip()]
        if not paths:
            return

        poll_interval = max(0.2, _safe_float(cloud_cfg.get("poll_interval_sec"), 1.0))
        stable_checks_raw = cloud_cfg.get("stable_checks", 1)
        try:
            stable_checks = max(1, int(stable_checks_raw or 1))
        except Exception:
            stable_checks = 1

        deadline = time.monotonic() + verify_timeout
        last_snapshot = None
        stable_hits = 0
        while time.monotonic() < deadline:
            snapshot = []
            all_ready = True
            for path in paths:
                try:
                    exists = os.path.exists(path)
                    if not exists:
                        all_ready = False
                        snapshot.append((path, False, -1, -1))
                        continue
                    stat = os.stat(path)
                    size = stat.st_size if os.path.isfile(path) else -1
                    mtime = getattr(stat, "st_mtime_ns", int(stat.st_mtime * 1_000_000_000))
                    snapshot.append((path, True, size, mtime))
                except Exception:
                    all_ready = False
                    snapshot.append((path, False, -1, -1))

            if all_ready and snapshot == last_snapshot:
                stable_hits += 1
            else:
                stable_hits = 1 if all_ready else 0
                last_snapshot = snapshot if all_ready else None

            if stable_hits >= stable_checks:
                return

            await asyncio.sleep(poll_interval)

        if label:
            logger.info("[CloudSync] timeout waiting for %s", label)
    except Exception as e:
        logger.debug("[CloudSync] skip wait for %s: %s", label, e)


from behavior_telemetry import CollectionBehaviorBot  # noqa: E402

# Ã¢â€â‚¬Ã¢â€â‚¬ Module-level constants Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
# Only block heavy media. Keep image/css/font visible so the user can supervise
# Chromium and ASP.X layout-dependent buttons remain easy to verify.
_BLOCKED_RESOURCES: frozenset = frozenset({"media"})
OUTPUT_CONTAINER_NAME = "VBSTC_PORTAL"
LEGACY_OUTPUT_CONTAINER_NAMES = {"PORTAL_VB_STC"}


def _layout_dirs() -> tuple[str, str, str]:
    """Return script, work, and state dirs for both legacy and portable layouts."""
    script_dir = os.path.dirname(os.path.abspath(__file__))
    work_dir = os.path.dirname(script_dir)
    if os.path.basename(work_dir).lower() == "stc_work":
        return script_dir, work_dir, os.path.dirname(work_dir)
    if os.path.exists(os.path.join(script_dir, "portable_setup.py")):
        return script_dir, script_dir, script_dir
    return script_dir, work_dir, os.path.dirname(work_dir)


# COT export Excel
_EXCEL_COLUMNS: list[str] = [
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

_EXCEL_HEADER_RENAMES = {
    "Record_ID": "Record ID",
    "Số ký hiệu": "ký hiệu",
    "Trích yếu": "trích yếu",
    "Cơ quan ban hành": "cơ quan ban hành",
    "Ngày đến": "ngày đến",
    "NgÃ y ban hÃ nh": "ngay_van_ban_col",
    "Hạn xử lý": "hạn xử lý",
    "Tracelog": "tracelog",
    "Lý do kết thúc văn bản": "lý do kết thúc văn bản",
    "Lí do kết thúc văn bản": "lý do kết thúc văn bản",
    "lí do kết thúc văn bản": "lý do kết thúc văn bản",
    "Tra lai VB": "Trả lại VB",
    "trả lại vb": "Trả lại VB",
    "Tra lại VB": "Trả lại VB",
    "Chuyen xu ly": "Chuyển xử lý",
    "chuyển xử lý": "Chuyển xử lý",
    "Chuyen van ban": "Chuyển xử lý",
    "chuyển văn bản": "Chuyển xử lý",
    "Van ban tra loi": "Văn bản trả lời",
    "văn bản trả lời": "Văn bản trả lời",
    "delete_data": "Xoá dữ liệu",
    "xoa_du_lieu": "Xoá dữ liệu",
    "Xóa dữ liệu": "Xoá dữ liệu",
}

# CÃ¡Â»â„¢t export Excel Ã¢â‚¬â€ Ã„â€˜Ã¡Â»â€¹nh nghÃ„Â©a 1 lÃ¡ÂºÂ§n, dÃƒÂ¹ng Ã¡Â»Å¸ 2 nÃ†Â¡i


# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â
# SECTION 0 Ã¢â‚¬â€ SELF-CHECK: RUFF + BLACK TÃ¡Â»Â° Ã„ÂÃ¡Â»ËœNG
#
# MÃ¡Â»Â¤C TIÃƒÅ U: MÃ¡Â»â€”i lÃ¡ÂºÂ§n chÃ¡ÂºÂ¡y file, tÃ¡Â»Â± kiÃ¡Â»Æ’m tra format + lint violations.
# DÃƒÂ¹ng subprocess Ã„â€˜Ã¡Â»Æ’ gÃ¡Â»Âi tool chÃƒÂ­nh thÃ¡Â»Â©c Ã¢â‚¬â€ khÃƒÂ´ng dÃƒÂ¹ng Python API (unstable).
# KHÃƒâ€NG block chÃ†Â°Ã†Â¡ng trÃƒÂ¬nh Ã¢â‚¬â€ chÃ¡Â»â€° cÃ¡ÂºÂ£nh bÃƒÂ¡o Ã„â€˜Ã¡Â»Æ’ developer biÃ¡ÂºÂ¿t.
# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â


def _run_tool(tool: str, args: list[str], this_file: str) -> tuple[int, str, str]:
    """ChÃ¡ÂºÂ¡y black hoÃ¡ÂºÂ·c ruff qua subprocess. TrÃ¡ÂºÂ£ (returncode, stdout, stderr)."""
    try:
        result = subprocess.run(
            [sys.executable, "-m", tool, *args, this_file],
            capture_output=True,
            text=True,
            timeout=30,
        )
        missing_module_markers = (f"No module named {tool}", f"No module named {tool!r}")
        if result.returncode != 0 and any(
            marker in (result.stderr or "") for marker in missing_module_markers
        ):
            return -1, result.stdout, result.stderr
        return result.returncode, result.stdout, result.stderr
    except FileNotFoundError:
        return -1, "", f"{tool} not installed"
    except subprocess.TimeoutExpired:
        return -1, "", f"{tool} timed out"
    except Exception as e:
        return -1, "", str(e)


def _self_check(auto_fix: bool = False) -> dict:
    """
    Self-check: Ruff lint + Black format-check tÃ¡Â»Â± Ã„â€˜Ã¡Â»â„¢ng.

    GÃ¡Â»Âi Ã¡Â»Å¸ Ã„â€˜Ã¡ÂºÂ§u __main__ vÃƒÂ  khi import lÃ¡ÂºÂ§n Ã„â€˜Ã¡ÂºÂ§u.
    KHÃƒâ€NG raise exception Ã¢â‚¬â€ warn only.

    Args:
        auto_fix: nÃ¡ÂºÂ¿u True, Ruff sÃ¡ÂºÂ½ tÃ¡Â»Â± sÃ¡Â»Â­a lÃ¡Â»â€”i cÃƒÂ³ thÃ¡Â»Æ’ auto-fix.
    Returns:
        dict vÃ¡Â»â€ºi keys: black_ok, ruff_ok, black_msg, ruff_msg
    """
    this_file = os.path.abspath(__file__)
    result = {"black_ok": True, "ruff_ok": True, "black_msg": "", "ruff_msg": ""}

    # Black: --check chÃ¡Â»â€° bÃƒÂ¡o, khÃƒÂ´ng sÃ¡Â»Â­a file
    black_code, black_out, black_err = _run_tool(
        "black", ["--check", "--quiet", "--line-length", "99"], this_file
    )
    if black_code == -1:
        result["black_msg"] = f"Black chÃ†Â°a cÃƒÂ i: {black_err} (pip install black)"
        logger.warning(f"[SelfCheckÃ‚Â·Black] {result['black_msg']}")
    elif black_code == 0:
        result["black_msg"] = "OK"
        logger.info("[SelfCheckÃ‚Â·Black] OK")
    else:
        result["black_ok"] = False
        detail = (black_err or black_out).strip().splitlines()
        result["black_msg"] = (
            f"CÃ¡ÂºÂ¦N REFORMAT Ã¢â‚¬â€ `python -m black {os.path.basename(this_file)}`\n"
            + "\n".join(f"  {line}" for line in detail[:10])
        )
        logger.warning(f"[SelfCheckÃ‚Â·Black]\n{result['black_msg']}")

    # Ruff: --fix nÃ¡ÂºÂ¿u auto_fix=True
    ruff_args = ["check", "--output-format=full"]
    if auto_fix:
        ruff_args.append("--fix")
    ruff_code, ruff_out, ruff_err = _run_tool("ruff", ruff_args, this_file)
    if ruff_code == -1:
        result["ruff_msg"] = f"Ruff chÃ†Â°a cÃƒÂ i: {ruff_err} (pip install ruff)"
        logger.warning(f"[SelfCheckÃ‚Â·Ruff] {result['ruff_msg']}")
    elif ruff_code == 0:
        result["ruff_msg"] = "fixed vÃƒÂ  clean" if auto_fix else "OK"
        logger.info(f"[SelfCheckÃ‚Â·Ruff] {result['ruff_msg']}")
    else:
        result["ruff_ok"] = False
        lines = (ruff_out or ruff_err).strip().splitlines()
        preview = "\n".join(f"  {line}" for line in lines[:15])
        more = f"\n  ... vÃƒÂ  {len(lines) - 15} dÃƒÂ²ng nÃ¡Â»Â¯a" if len(lines) > 15 else ""
        result["ruff_msg"] = (
            f"{len(lines)} violation(s) Ã¢â‚¬â€ "
            f"`python -m ruff check --fix {os.path.basename(this_file)}`\n" + preview + more
        )
        logger.warning(f"[SelfCheckÃ‚Â·Ruff]\n{result['ruff_msg']}")

    if result["black_ok"] and result["ruff_ok"]:
        logger.info("[SelfCheck] File clean - Black OK | Ruff OK")
    else:
        issues = []
        if not result["black_ok"]:
            issues.append("Black cÃ¡ÂºÂ§n reformat")
        if not result["ruff_ok"]:
            issues.append("Ruff cÃƒÂ³ violation")
        logger.warning(f"[SelfCheck] Warning: {' | '.join(issues)} - program will continue.")
    return result


# TÃ¡Â»Â± Ã„â€˜Ã¡Â»â„¢ng chÃ¡ÂºÂ¡y khi import lÃ¡ÂºÂ§n Ã„â€˜Ã¡ÂºÂ§u Ã¢â‚¬â€ phÃƒÂ¡t hiÃ¡Â»â€¡n vÃ¡ÂºÂ¥n Ã„â€˜Ã¡Â»Â format sÃ¡Â»â€ºm nhÃ¡ÂºÂ¥t
try:
    if os.environ.get("STC_SKIP_SELF_CHECK", "").strip().lower() in {"1", "true", "yes", "on"}:
        logger.info("[SelfCheck] import-time check skipped by STC_SKIP_SELF_CHECK=1")
    else:
        _self_check(auto_fix=False)
except Exception:
    pass


# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â
# SECTION 1 Ã¢â‚¬â€ TÃ¡ÂºÂ¦NG 1: NETWORK LAYER
# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â


def _repair_ui_text(value: object) -> str:
    """Best-effort repair for legacy mojibake before text reaches Tkinter."""
    text = str(value or "")
    if not text:
        return ""
    placeholder = "__STC_UI_LINEBREAK__"
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", placeholder)
    text = lean_raw_value(text).replace(placeholder, "\n")
    text = re.sub(r"[ \t]*\n[ \t]*", "\n", text)
    markers = ("Ã", "Â", "Ä", "á»", "â", "??")
    if not any(marker in text for marker in markers):
        return text
    for enc in ("latin1", "cp1252"):
        try:
            repaired = text.encode(enc, errors="strict").decode("utf-8", errors="strict")
        except Exception:
            continue
        if repaired and sum(marker in repaired for marker in markers) < sum(
            marker in text for marker in markers
        ):
            return repaired
    return text


def _popup_has_broken_vietnamese(text: str) -> bool:
    sample = str(text or "")
    if not sample:
        return False
    markers = ("Ã", "Â", "Ä", "á»", "â", "??", "?ng", "?i", "?n", "?t")
    lowered = sample.lower()
    return any(marker.lower() in lowered for marker in markers)

def _popup_ascii_preview(text: str) -> str:
    raw = _repair_ui_text(text)
    folded = (
        unicodedata.normalize("NFKD", raw).encode("ascii", "ignore").decode("ascii")
    )
    folded = re.sub(r"[ \t]+", " ", folded)
    folded = re.sub(r"[ \t]*\n[ \t]*", "\n", folded).strip()
    return folded

def _popup_english_summary(title: str, message: str, is_error: bool = False) -> str:
    blob = f"{_popup_ascii_preview(title)}\n{_popup_ascii_preview(message)}".lower()
    has_zero_error_counter = any(
        token in blob
        for token in ("loi: 0", "loi 0", "error: 0", "error 0", "err: 0", "err 0")
    )
    has_completion_marker = any(token in blob for token in ("complete", "hoan tat", "finished", "done"))
    if is_error or (
        not has_completion_marker
        and not has_zero_error_counter
        and any(
        token in blob
        for token in ("error", "crash", "exception", "fail", "loi", "dung som")
        )
    ):
        return "An error occurred. Please check the log and retry later."
    if any(token in blob for token in ("download", "tai file", "xac nhan", "confirm")):
        return "Please confirm your action to continue the download flow."
    if any(token in blob for token in ("delete", "xoa file", "old file", "giu lai")):
        return "Please choose whether to delete the old file or keep it."
    if has_completion_marker:
        return "Task completed. Review the result summary and logs if needed."
    return "If Vietnamese text is hard to read, please use this English explanation."

def _popup_with_english_fallback(
    title: str, message: str, is_error: bool = False
) -> tuple[str, str]:
    safe_title = _repair_ui_text(title).strip() or ("Error" if is_error else "Notification")
    safe_message = _repair_ui_text(message).strip()
    english_title = "Error" if is_error else "Notice"
    english_summary = _popup_english_summary(safe_title, safe_message, is_error=is_error)
    ascii_preview = _popup_ascii_preview(safe_message)

    if _popup_has_broken_vietnamese(safe_title):
        safe_title = f"{safe_title} | {english_title}"

    english_block = f"[English]\n{english_summary}"
    if ascii_preview and ascii_preview.lower() != safe_message.lower():
        english_block += f"\n\n[ASCII Preview]\n{ascii_preview}"

    if safe_message:
        safe_message = f"{safe_message}\n\n{english_block}"
    else:
        safe_message = english_block
    return safe_title, safe_message

def _popup_mode() -> str:
    aliases = {
        "on": "interactive",
        "show": "interactive",
        "interactive": "interactive",
        "choices": "passive",
        "choice_only": "passive",
        "prompt_only": "passive",
        "passive": "passive",
        "off": "log_only",
        "none": "log_only",
        "disabled": "log_only",
        "disable": "log_only",
        "silent": "log_only",
        "log_only": "log_only",
        "default": "auto_default",
        "default_only": "auto_default",
        "auto_default": "auto_default",
        "auto": "auto",
    }

    env_mode = str(os.environ.get("STC_POPUP_MODE", "") or "").strip().lower()
    if env_mode:
        normalized = aliases.get(env_mode, env_mode)
    else:
        ui_rules = _load_runtime_rules().get("ui_behavior", {})
        if not isinstance(ui_rules, dict):
            ui_rules = {}
        raw_mode = str(ui_rules.get("popup_mode", "auto") or "auto").strip().lower()
        normalized = aliases.get(raw_mode, raw_mode)

    if normalized == "auto":
        return "passive" if "--detached" in sys.argv else "interactive"
    if normalized in {"interactive", "passive", "log_only", "auto_default"}:
        return normalized
    return "passive" if "--detached" in sys.argv else "interactive"


def _popup_auto_timeout_seconds() -> int:
    """Unified popup auto-continue timeout."""
    return 10

def update_widget(
    metrics: str,
    mode: str = "indeterminate",
    val: int = 0,
    maximum: int = 100,
    stage: str = "",
    status: str = "",
    detail: str = "",
    level: str = "INFO",
    emit_toast: bool = False,
    context: dict | None = None,
) -> None:
    try:
        _progress_monitor_watchdog_ping()
    except Exception as exc:
        logger.debug("[ProgressMonitor] watchdog ping skipped: %s", exc)
    safe_metrics = _repair_ui_text(metrics)
    safe_status = _repair_ui_text(status) if status else ""
    safe_detail = _repair_ui_text(detail) if detail else safe_metrics
    if mode == "determinate" and maximum > 0:
        update_status_context(
            stage=stage or None,
            current=val,
            total=maximum,
            summary=safe_status or safe_metrics.splitlines()[0],
            detail=safe_detail,
            level=level,
            emit=emit_toast,
            extras=context,
        )
    else:
        update_status_context(
            stage=stage or None,
            summary=safe_status or safe_metrics.splitlines()[0],
            detail=safe_detail,
            level=level,
            emit=False,
            extras=context,
        )
    if hasattr(builtins, "widget_instance"):
        builtins.widget_instance.update(
            metrics=safe_metrics,
            status=safe_status,
            detail=safe_detail,
            level=level,
            progress_mode=mode,
            progress_val=val,
            progress_max=maximum,
        )


def _popup_font_candidates() -> list[str]:
    # Force popup font to Tahoma for cross-machine consistency.
    # English: fixed popup font to avoid display variance.
    return ["Tahoma", "Arial"]


def _apply_tk_window_defaults(
    root, *, preferred_font: str = "Tahoma", font_size: int = 10
) -> str:
    """Apply consistent, readable styling for Tk windows on mixed Windows machines."""
    font_family = "Arial"
    try:
        import tkinter.font as tkfont

        families = {str(name).strip().lower(): str(name) for name in tkfont.families(root)}
        for candidate in [preferred_font, *_popup_font_candidates()]:
            resolved = families.get(str(candidate).strip().lower())
            if resolved:
                font_family = resolved
                break
    except Exception:
        font_family = _preferred_ui_font_family(
            root,
            preferred=preferred_font,
            fallback="Arial",
        )
    root.option_add("*Font", (font_family, font_size))
    try:
        root.configure(bg="white")
    except Exception:
        pass
    return font_family


def _set_tk_window_passive_style(root) -> None:
    """Apply non-activating helper-window style on Windows before the popup is shown."""
    if os.name != "nt":
        return
    try:
        import ctypes

        GWL_EXSTYLE = -20
        WS_EX_TOOLWINDOW = 0x00000080
        WS_EX_NOACTIVATE = 0x08000000
        user32 = ctypes.windll.user32
        hwnd = int(root.winfo_id())
        ex_style = user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
        desired = ex_style | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE
        if desired != ex_style:
            user32.SetWindowLongW(hwnd, GWL_EXSTYLE, desired)
    except Exception:
        pass


def _make_tk_window_non_intrusive(root) -> None:
    """Keep helper popups visible without stealing keyboard/mouse focus."""
    def _apply_no_activate() -> None:
        if os.name != "nt":
            return
        try:
            import ctypes

            SWP_NOSIZE = 0x0001
            SWP_NOMOVE = 0x0002
            SWP_NOZORDER = 0x0004
            SWP_NOACTIVATE = 0x0010
            SWP_SHOWWINDOW = 0x0040
            hwnd = int(root.winfo_id())
            ctypes.windll.user32.SetWindowPos(
                hwnd,
                0,
                0,
                0,
                0,
                0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW,
            )
        except Exception:
            pass

    try:
        root.attributes("-topmost", False)
    except Exception:
        pass
    try:
        root.after(250, lambda: root.attributes("-topmost", False))
    except Exception:
        pass
    try:
        root.update_idletasks()
    except Exception:
        pass
    try:
        _set_tk_window_passive_style(root)
    except Exception:
        pass
    try:
        root.after(50, _apply_no_activate)
        root.after(350, _apply_no_activate)
        root.after(1200, _apply_no_activate)
    except Exception:
        pass


def _popup_palette(level: str = "info") -> dict:
    key = str(level or "info").strip().lower()
    palettes = {
        "info": {
            "accent": "#1565C0",
            "accent_soft": "#EAF2FF",
            "border": "#C9D7EE",
            "badge": "INFO",
            "title": "#0F172A",
            "text": "#1F2937",
            "muted": "#6B7280",
        },
        "success": {
            "accent": "#17803D",
            "accent_soft": "#EAF7EF",
            "border": "#BEDFC8",
            "badge": "DONE",
            "title": "#0F172A",
            "text": "#1F2937",
            "muted": "#6B7280",
        },
        "warning": {
            "accent": "#D68910",
            "accent_soft": "#FFF5E6",
            "border": "#F2D8A6",
            "badge": "WAIT",
            "title": "#0F172A",
            "text": "#1F2937",
            "muted": "#6B7280",
        },
        "error": {
            "accent": "#C62828",
            "accent_soft": "#FDECEC",
            "border": "#E7B8B8",
            "badge": "ERR",
            "title": "#0F172A",
            "text": "#1F2937",
            "muted": "#6B7280",
        },
    }
    return dict(palettes.get(key, palettes["info"]))


def _build_popup_shell(
    root,
    *,
    font_family: str,
    title: str,
    subtitle: str = "",
    level: str = "info",
    badge: str = "",
) -> dict:
    import tkinter as tk

    palette = _popup_palette(level)
    host = tk.Frame(root, bg="#F3F6FA", padx=12, pady=12)
    host.pack(fill="both", expand=True)

    card = tk.Frame(
        host,
        bg="white",
        highlightbackground=palette["border"],
        highlightthickness=1,
        bd=0,
    )
    card.pack(fill="both", expand=True)

    accent = tk.Frame(card, bg=palette["accent"], width=8)
    accent.pack(side="left", fill="y")

    body = tk.Frame(card, bg="white", padx=12, pady=10)
    body.pack(side="left", fill="both", expand=True)

    header = tk.Frame(body, bg="white")
    header.pack(fill="x")
    tk.Label(
        header,
        text=(badge or palette["badge"]).strip() or palette["badge"],
        bg=palette["accent"],
        fg="white",
        padx=7,
        pady=2,
        font=(font_family, 8, "bold"),
    ).pack(side="left")
    tk.Label(
        header,
        text=_repair_ui_text(title),
        bg="white",
        fg=palette["title"],
        font=(font_family, 10, "bold"),
        anchor="w",
        justify="left",
        wraplength=420,
    ).pack(side="left", padx=(8, 0), fill="x", expand=True)

    if subtitle:
        tk.Label(
            body,
            text=_repair_ui_text(subtitle),
            bg="white",
            fg=palette["muted"],
            font=(font_family, 9),
            anchor="w",
            justify="left",
            wraplength=430,
        ).pack(fill="x", pady=(7, 0))

    return {"host": host, "card": card, "body": body, "palette": palette}


def _create_popup_button(
    parent,
    *,
    text: str,
    command,
    font_family: str,
    variant: str = "secondary",
    width: Optional[int] = None,
):
    import tkinter as tk

    styles = {
        "primary": {
            "bg": "#1565C0",
            "fg": "white",
            "border": "#1565C0",
            "active": "#0F4AA0",
        },
        "secondary": {
            "bg": "#FFFFFF",
            "fg": "#1F2937",
            "border": "#CBD5E1",
            "active": "#F8FAFC",
        },
        "warning": {
            "bg": "#F0AD4E",
            "fg": "#111827",
            "border": "#E49B2F",
            "active": "#E39A38",
        },
        "danger": {
            "bg": "#C62828",
            "fg": "white",
            "border": "#C62828",
            "active": "#A61F1F",
        },
        "success": {
            "bg": "#17803D",
            "fg": "white",
            "border": "#17803D",
            "active": "#126430",
        },
    }
    style = styles.get(variant, styles["secondary"])
    kwargs = {}
    if width is not None:
        kwargs["width"] = width
    return tk.Button(
        parent,
        text=_repair_ui_text(text),
        command=command,
        bg=style["bg"],
        fg=style["fg"],
        activebackground=style["active"],
        activeforeground=style["fg"],
        highlightbackground=style["border"],
        highlightcolor=style["border"],
        highlightthickness=1,
        relief="flat",
        bd=0,
        padx=10,
        pady=5,
        font=(font_family, 9, "bold"),
        cursor="hand2",
        **kwargs,
    )


def _create_popup_entry(
    parent,
    *,
    font_family: str,
    textvariable=None,
    show: Optional[str] = None,
    width: Optional[int] = None,
):
    import tkinter as tk

    kwargs = {}
    if width is not None:
        kwargs["width"] = width
    return tk.Entry(
        parent,
        textvariable=textvariable,
        show=show,
        relief="flat",
        bd=0,
        highlightbackground="#CBD5E1",
        highlightcolor="#1565C0",
        highlightthickness=1,
        insertbackground="#111827",
        bg="white",
        fg="#111827",
        font=(font_family, 10),
        **kwargs,
    )


def _launch_progress_monitor_if_needed(
    work_dir: str,
    checkpoint_file: str,
    task_log_path: str,
    *,
    force: bool = False,
) -> None:
    enabled_raw = str(
        os.environ.get(
            "STC_ENABLE_PROGRESS_MONITOR",
            "1",
        )
        or ""
    ).strip().lower()
    if enabled_raw not in {"1", "true", "yes", "on"}:
        return

    launch_key = f"{os.path.abspath(checkpoint_file)}|{os.path.abspath(task_log_path)}"
    if (
        not force
        and getattr(builtins, "stc_progress_monitor_launch_key", "") == launch_key
    ):
        return

    setattr(
        builtins,
        "stc_progress_monitor_runtime",
        {
            "work_dir": work_dir,
            "checkpoint_file": checkpoint_file,
            "task_log_path": task_log_path,
        },
    )

    monitor_script = os.path.join(work_dir, "stc_progress_monitor.py")
    if not os.path.exists(monitor_script):
        logger.warning("[ProgressMonitor] script not found: %s", monitor_script)
        return

    snapshot_path = os.path.join(work_dir, "logs", "task_progress_state.json")
    runtime_log_path = os.path.join(work_dir, "logs", "task_runtime.log")
    lock_path = os.path.join(work_dir, "logs", "task_progress_monitor.lock")
    stop_request_path = _graceful_stop_request_path(work_dir, checkpoint_file)
    _kill_orphan_progress_monitors(work_dir)
    try:
        if os.path.exists(lock_path):
            existing = _read_json_file(lock_path)
            old_pid = int((existing or {}).get("pid", 0) or 0)
            if old_pid:
                try:
                    os.kill(old_pid, 0)
                    logger.info(
                        "[ProgressMonitor] recycling existing monitor pid=%s for fresh visible session",
                        old_pid,
                    )
                    try:
                        os.kill(old_pid, signal.SIGTERM)
                    except Exception:
                        try:
                            subprocess.run(
                                ["taskkill", "/PID", str(old_pid), "/T", "/F"],
                                stdout=subprocess.DEVNULL,
                                stderr=subprocess.DEVNULL,
                                check=False,
                                timeout=5,
                                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                            )
                        except Exception:
                            pass
                    deadline = time.time() + 3.0
                    while time.time() < deadline:
                        if not _pid_alive(old_pid):
                            break
                        time.sleep(0.1)
                    try:
                        if os.path.exists(lock_path):
                            os.remove(lock_path)
                    except Exception:
                        pass
                except OSError:
                    pass
    except Exception as exc:
        logger.warning("[ProgressMonitor] preflight lock check failed: %s", exc)
    env = os.environ.copy()
    env["STC_STATUS_SNAPSHOT"] = snapshot_path
    base_cmd = [
        "-X",
        "utf8",
        monitor_script,
        "--workdir",
        work_dir,
        "--log",
        runtime_log_path,
        "--checkpoint",
        checkpoint_file,
        "--snapshot",
        snapshot_path,
        "--task-log",
        task_log_path,
        "--lock",
        lock_path,
        "--stop-request",
        stop_request_path,
        "--mini",
    ]
    py_exec_gui = _resolve_real_python_executable(gui=True)
    if not (py_exec_gui and os.path.exists(py_exec_gui)):
        setattr(builtins, "stc_progress_monitor_launch_key", "")
        logger.warning(
            "[ProgressMonitor] launch skipped: gui python executable not available for single-path monitor launch."
        )
        return

    launch_attempts: list[tuple[str, str, int]] = [("pythonw", py_exec_gui, 0)]

    errors: list[str] = []
    for mode_name, py_exec, creation_flags in launch_attempts:
        try:
            subprocess.Popen(
                [py_exec, *base_cmd],
                cwd=work_dir,
                env=env,
                creationflags=creation_flags,
                close_fds=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
        except Exception as exc:
            errors.append(f"{mode_name}: {exc}")
            continue

        claimed_pid = 0
        deadline = time.time() + 4.0
        while time.time() < deadline:
            payload = _read_json_file(lock_path)
            claimed_pid = int((payload or {}).get("pid", 0) or 0)
            if claimed_pid and _pid_alive(claimed_pid):
                setattr(builtins, "stc_progress_monitor_launch_key", launch_key)
                logger.info(
                    "[ProgressMonitor] launched mode=%s monitor_pid=%s lock=%s",
                    mode_name,
                    claimed_pid,
                    lock_path,
                )
                return
            time.sleep(0.1)

        try:
            if os.path.exists(lock_path):
                os.remove(lock_path)
        except Exception:
            pass
        errors.append(f"{mode_name}: no lock claimed")

    setattr(builtins, "stc_progress_monitor_launch_key", "")
    logger.warning(
        "[ProgressMonitor] launch failed after %s attempt(s): %s",
        len(launch_attempts),
        " | ".join(errors) if errors else "no launch candidate",
    )


def _pid_alive(pid: int) -> bool:
    if int(pid or 0) <= 0:
        return False
    try:
        os.kill(int(pid), 0)
        return True
    except PermissionError:
        return True
    except OSError:
        return False


def _kill_orphan_progress_monitors(work_dir: str, *, keep_pid: int = 0) -> None:
    if os.name != "nt":
        return
    monitor_script = os.path.join(work_dir, "stc_progress_monitor.py")
    if not os.path.exists(monitor_script):
        return
    escaped_script = monitor_script.replace("\\", "\\\\").replace("'", "''")
    escaped_workdir = work_dir.replace("\\", "\\\\").replace("'", "''")
    powershell_code = (
        "$items = Get-CimInstance Win32_Process -ErrorAction SilentlyContinue | "
        "Where-Object { $_.Name -match 'pythonw?\\.exe|powershell\\.exe' -and $_.CommandLine } | "
        f"Where-Object {{ $_.CommandLine -like '*{escaped_script}*' -or $_.CommandLine -like '*{escaped_workdir}*stc_progress_monitor.py*' }} | "
        "Select-Object -ExpandProperty ProcessId"
    )
    try:
        proc = subprocess.run(
            [
                "powershell.exe",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-Command",
                powershell_code,
            ],
            cwd=work_dir,
            text=True,
            capture_output=True,
            timeout=8,
            check=False,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except Exception as exc:
        logger.debug("[ProgressMonitor] orphan monitor probe failed: %s", exc)
        return
    pids: list[int] = []
    for raw in (proc.stdout or "").splitlines():
        try:
            pid_value = int(str(raw).strip())
        except Exception:
            continue
        if pid_value > 0 and pid_value != int(keep_pid or 0):
            pids.append(pid_value)
    for pid_value in sorted(set(pids), reverse=True):
        try:
            subprocess.run(
                ["taskkill", "/PID", str(pid_value), "/T", "/F"],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                check=False,
                timeout=5,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            logger.info("[ProgressMonitor] cleaned orphan monitor pid=%s", pid_value)
        except Exception as exc:
            logger.debug("[ProgressMonitor] orphan cleanup failed pid=%s err=%s", pid_value, exc)


class _GracefulStopRequested(RuntimeError):
    """Soft stop requested by the user; persist checkpoint and exit cleanly."""


def _graceful_stop_request_path(work_dir: str, checkpoint_file: str) -> str:
    logs_dir = os.path.join(work_dir, "logs")
    try:
        os.makedirs(logs_dir, exist_ok=True)
    except Exception:
        pass
    checkpoint_name = os.path.splitext(os.path.basename(checkpoint_file or "checkpoint"))[0] or "checkpoint"
    safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", checkpoint_name).strip("._-") or "checkpoint"
    return os.path.join(logs_dir, f"{safe_name}.stop_request.json")


def _read_graceful_stop_request(stop_request_path: str) -> dict:
    if not stop_request_path:
        return {}
    try:
        return _read_json_file(stop_request_path) or {}
    except Exception:
        return {}


def _clear_graceful_stop_request(stop_request_path: str) -> None:
    if not stop_request_path:
        return
    try:
        os.remove(stop_request_path)
    except FileNotFoundError:
        return
    except Exception as exc:
        logger.warning("[SoftStop] Could not clear stop request: %s", exc)


def _raise_if_graceful_stop_requested(
    *,
    stop_request_path: str,
    state: dict,
    checkpoint_file: str,
    phase: str,
    record_id: str = "",
    symbol: str = "",
) -> None:
    request = _read_graceful_stop_request(stop_request_path)
    if not request:
        return
    requested_at = str(request.get("requested_at", "") or "").strip()
    requested_by = str(request.get("requested_by", "") or "").strip()
    phase_text = phase.strip() or str(state.get("last_stage", "") or "").strip() or "Task"
    detail = f"Soft stop requested during {phase_text}"
    if record_id:
        detail += f" | record={record_id}"
    if symbol:
        detail += f" | symbol={symbol}"
    state["last_stage"] = "StopRequested"
    state["last_error"] = detail
    state["last_error_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    state["graceful_stop_requested_at"] = requested_at
    state["graceful_stop_requested_by"] = requested_by
    save_checkpoint(checkpoint_file, state)
    try:
        update_status_context(
            stage="StopRequested",
            summary="Da nhan lenh dung mem | Soft stop requested",
            detail=detail,
            level="WARNING",
            extras={
                "last_issue": detail,
                "record_id": record_id or state.get("current_record_id", ""),
                "symbol": symbol or state.get("current_symbol", ""),
            },
        )
    except Exception:
        pass
    logger.warning("[SoftStop] %s requested_at=%s requested_by=%s", detail, requested_at, requested_by)
    raise _GracefulStopRequested(detail)


def _progress_monitor_alive(lock_path: str) -> bool:
    try:
        if not lock_path or not os.path.exists(lock_path):
            return False
        payload = _read_json_file(lock_path)
        return _pid_alive(int((payload or {}).get("pid", 0) or 0))
    except Exception:
        return False


def _local_machine_identity() -> dict:
    return {
        "machine": str(os.environ.get("COMPUTERNAME", "") or platform.node() or "").strip(),
        "user": str(os.environ.get("USERNAME", "") or "").strip(),
    }


def _lock_belongs_to_local_machine(payload: dict | None) -> bool:
    payload = payload or {}
    lock_machine = str(payload.get("machine", "") or "").strip().lower()
    local_machine = str(_local_machine_identity().get("machine", "") or "").strip().lower()
    if not lock_machine or not local_machine:
        return True
    return lock_machine == local_machine


def _acquire_task_runner_lock(work_dir: str) -> str:
    """Prevent two production runners from writing the same checkpoint/Excel at once."""
    logs_dir = os.path.join(work_dir, "logs")
    os.makedirs(logs_dir, exist_ok=True)
    lock_path = os.path.join(logs_dir, "daily_task_vb_den.runner.lock")
    current_pid = os.getpid()
    identity = _local_machine_identity()
    payload = {
        "pid": current_pid,
        "started_at": datetime.now().isoformat(timespec="seconds"),
        "machine": identity["machine"],
        "user": identity["user"],
        "work_dir": work_dir,
        "args": sys.argv,
    }
    for _ in range(2):
        try:
            fd = os.open(lock_path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            with os.fdopen(fd, "w", encoding="utf-8") as fh:
                json.dump(payload, fh, ensure_ascii=False, indent=2)
            logger.info("[RunnerLock] acquired lock=%s pid=%s", lock_path, current_pid)
            return lock_path
        except FileExistsError:
            existing = _read_json_file(lock_path)
            if not _lock_belongs_to_local_machine(existing):
                existing_machine = str((existing or {}).get("machine", "") or "").strip() or "unknown-machine"
                existing_user = str((existing or {}).get("user", "") or "").strip()
                logger.error(
                    "[RunnerLock] lock belongs to another machine machine=%s user=%s lock=%s; refusing second runner on this shared folder",
                    existing_machine,
                    existing_user or "unknown-user",
                    lock_path,
                )
                raise RuntimeError(
                    f"runner lock is owned by another machine: {existing_machine}"
                    + (f" ({existing_user})" if existing_user else "")
                )
            existing_pid = int((existing or {}).get("pid", 0) or 0)
            if existing_pid and _pid_alive(existing_pid):
                logger.error(
                    "[RunnerLock] another runner is active pid=%s lock=%s; exiting duplicate pid=%s",
                    existing_pid,
                    lock_path,
                    current_pid,
                )
                sys.exit(0)
            try:
                os.remove(lock_path)
                logger.warning("[RunnerLock] removed stale lock=%s pid=%s", lock_path, existing_pid)
            except Exception as exc:
                raise RuntimeError(f"cannot clear stale runner lock {lock_path}: {exc}") from exc
    raise RuntimeError(f"cannot acquire runner lock {lock_path}")


def _release_task_runner_lock(lock_path: str) -> None:
    if not lock_path:
        return
    try:
        payload = _read_json_file(lock_path)
        if not _lock_belongs_to_local_machine(payload):
            return
        if int((payload or {}).get("pid", 0) or 0) not in {0, os.getpid()}:
            return
        os.remove(lock_path)
        logger.info("[RunnerLock] released lock=%s", lock_path)
    except FileNotFoundError:
        pass
    except Exception as exc:
        logger.warning("[RunnerLock] release failed lock=%s err=%s", lock_path, exc)


def _is_terminal_task_stage(stage: str) -> bool:
    return str(stage or "").strip().lower() in {
        "done",
        "browserclosed",
        "fatalerror",
        "fatal_stop",
        "error",
        "stoprequested",
    }


def _disable_progress_monitor_relaunch() -> None:
    setattr(builtins, "stc_progress_monitor_disable_relaunch", True)
    setattr(builtins, "stc_progress_monitor_watchdog_next_ts", float("inf"))


def _should_launch_progress_monitor() -> bool:
    raw = str(os.environ.get("STC_PROGRESS_MONITOR_MODE", "") or "").strip().lower()
    if raw in {"1", "true", "yes", "on", "always"}:
        return True
    if raw in {"0", "false", "no", "off", "none", "disable", "disabled"}:
        return False
    if "--detached" in sys.argv:
        return _runtime_detached_live_monitor(default=False)
    return True


def _env_force_headless() -> bool | None:
    raw = str(os.environ.get("STC_FORCE_HEADLESS", "") or "").strip().lower()
    if raw in {"1", "true", "yes", "on"}:
        return True
    if raw in {"0", "false", "no", "off"}:
        return False
    return None


def _stop_progress_monitor_now(work_dir: str, label: str = "final") -> None:
    if not work_dir:
        return
    _disable_progress_monitor_relaunch()
    lock_path = os.path.join(work_dir, "logs", "task_progress_monitor.lock")
    if not os.path.exists(lock_path):
        return
    monitor_pid = 0
    try:
        payload = _read_json_file(lock_path) or {}
        monitor_pid = int((payload or {}).get("pid", 0) or 0)
    except Exception:
        monitor_pid = 0
    if monitor_pid and monitor_pid != os.getpid() and _pid_alive(monitor_pid):
        try:
            subprocess.run(
                ["taskkill", "/PID", str(monitor_pid), "/T", "/F"],
                capture_output=True,
                text=True,
                timeout=8,
                check=False,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            logger.info("[ProgressMonitor] %s forced stop pid=%s", label, monitor_pid)
        except Exception as exc:
            logger.debug("[ProgressMonitor] %s stop failed pid=%s err=%s", label, monitor_pid, exc)
    try:
        os.remove(lock_path)
    except FileNotFoundError:
        pass
    except Exception as exc:
        logger.debug("[ProgressMonitor] %s lock cleanup failed err=%s", label, exc)


def _progress_monitor_watchdog_ping() -> None:
    if "--detached" not in sys.argv:
        return
    if not _should_launch_progress_monitor():
        return
    if bool(getattr(builtins, "stc_progress_monitor_disable_relaunch", False)):
        return
    runtime = getattr(builtins, "stc_progress_monitor_runtime", None) or {}
    work_dir = str(runtime.get("work_dir", "") or "").strip()
    checkpoint_file = str(runtime.get("checkpoint_file", "") or "").strip()
    task_log_path = str(runtime.get("task_log_path", "") or "").strip()
    if not (work_dir and checkpoint_file and task_log_path):
        return
    try:
        checkpoint_state = load_checkpoint(checkpoint_file)
        if _is_terminal_task_stage(checkpoint_state.get("last_stage", "")):
            _disable_progress_monitor_relaunch()
            return
    except Exception:
        pass

    now = time.time()
    next_check_at = float(
        getattr(builtins, "stc_progress_monitor_watchdog_next_ts", 0.0) or 0.0
    )
    if now < next_check_at:
        return
    setattr(builtins, "stc_progress_monitor_watchdog_next_ts", now + 15.0)

    lock_path = os.path.join(work_dir, "logs", "task_progress_monitor.lock")
    if _progress_monitor_alive(lock_path):
        return

    logger.info("[ProgressMonitor] watchdog relaunch requested")
    _launch_progress_monitor_if_needed(
        work_dir,
        checkpoint_file,
        task_log_path,
        force=True,
    )


def _run_choice_popup_subprocess(
    *,
    title: str,
    heading: str,
    message: str,
    buttons: list[dict],
    default_result: str,
    timeout_s: int,
    countdown_template: str,
    geometry: str = "360x150+80+80",
) -> str:
    """Run a small blocking Tk decision popup in a subprocess and return the chosen result."""
    import subprocess
    import sys

    mode = _popup_mode()
    if mode in {"log_only", "auto_default"}:
        logger.info(
            "[PopupBypass][%s][choice] title=%s | default=%s",
            mode,
            _popup_ascii_preview(title),
            default_result,
        )
        return str(default_result)

    safe_title, safe_heading = _popup_with_english_fallback(title, heading, is_error=False)
    _, safe_message = _popup_with_english_fallback("", message, is_error=False)
    safe_countdown = _repair_ui_text(countdown_template)
    if _popup_has_broken_vietnamese(safe_countdown):
        safe_countdown = f"{safe_countdown} | Auto action in: {{seconds}}s"

    effective_timeout = _popup_auto_timeout_seconds()
    payload = {
        "title": safe_title,
        "heading": safe_heading,
        "message": safe_message,
        "buttons": [
            {
                "text": _repair_ui_text(button.get("text", "")),
                "result": str(button.get("result", "")),
                "bg": str(button.get("bg", "#f4f4f4")),
                "fg": str(button.get("fg", "#111111")),
                "width": int(button.get("width", 13)),
            }
            for button in buttons
        ],
        "default_result": str(default_result),
        "timeout_s": max(1, int(effective_timeout)),
        "countdown_template": safe_countdown,
        "geometry": geometry,
        "font_candidates": _popup_font_candidates(),
    }
    payload_literal = json.dumps(payload, ensure_ascii=False)
    code = f"""import json, sys, tkinter as tk
import tkinter.font as tkfont

payload = json.loads({json.dumps(payload_literal, ensure_ascii=False)})

def finish(result):
    print(result)
    sys.exit(0)

r = tk.Tk()
try:
    r.withdraw()
except Exception:
    pass
r.title(payload["title"])
r.geometry(payload["geometry"])
r.minsize(330, 130)
def _set_passive_style():
    try:
        import ctypes
        GWL_EXSTYLE = -20
        WS_EX_TOOLWINDOW = 0x00000080
        WS_EX_NOACTIVATE = 0x08000000
        user32 = ctypes.windll.user32
        hwnd = int(r.winfo_id())
        ex_style = user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
        desired = ex_style | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE
        if desired != ex_style:
            user32.SetWindowLongW(hwnd, GWL_EXSTYLE, desired)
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
            int(r.winfo_id()),
            0,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW,
        )
    except Exception:
        pass
try:
    r.attributes("-topmost", False)
except Exception:
    pass
_families = {{str(name).strip().lower(): str(name) for name in tkfont.families(r)}}
font_family = "Arial"
for _candidate in payload.get("font_candidates", []):
    _resolved = _families.get(str(_candidate).strip().lower())
    if _resolved:
        font_family = _resolved
        break
r.option_add("*Font", (font_family, 10))
r.configure(bg="#F3F6FA")
host = tk.Frame(r, bg="#F3F6FA", padx=12, pady=12)
host.pack(fill="both", expand=True)
card = tk.Frame(host, bg="white", highlightbackground="#C9D7EE", highlightthickness=1, bd=0)
card.pack(fill="both", expand=True)
accent = tk.Frame(card, bg="#1565C0", width=8)
accent.pack(side="left", fill="y")
body = tk.Frame(card, bg="white", padx=12, pady=10)
body.pack(side="left", fill="both", expand=True)
top = tk.Frame(body, bg="white")
top.pack(fill="x")
tk.Label(top, text="CHOICE", bg="#1565C0", fg="white", padx=7, pady=2, font=(font_family, 8, "bold")).pack(side="left")
tk.Label(top, text=payload["title"], bg="white", fg="#0F172A", font=(font_family, 10, "bold"), anchor="w", justify="left", wraplength=320).pack(side="left", padx=(8, 0), fill="x", expand=True)
tk.Label(
    body,
    text=payload["heading"],
    font=(font_family, 10, "bold"),
    fg="#1565C0",
    bg="white",
    wraplength=330,
    justify="left",
).pack(anchor="w", pady=(8, 3))
tk.Label(
    body,
    text=payload["message"],
    font=(font_family, 10),
    fg="#1F2937",
    bg="white",
    wraplength=330,
    justify="left",
).pack(anchor="w")
status = tk.Label(
    body,
    fg="#6B7280",
    bg="white",
    font=(font_family, 9, "bold"),
)
status.pack(anchor="w", pady=(5, 4))
buttons = tk.Frame(body, bg="white")
buttons.pack(anchor="center", pady=(2, 0))
pause_state = {{"paused": False}}
remaining_state = {{"value": int(payload["timeout_s"])}}

def make_btn(parent, text, command, bg, fg, width):
    border = bg if bg != "#f4f4f4" else "#CBD5E1"
    return tk.Button(
        parent,
        text=text,
        command=command,
        bg=bg,
        fg=fg,
        activebackground=bg,
        activeforeground=fg,
        highlightbackground=border,
        highlightcolor=border,
        highlightthickness=1,
        relief="flat",
        bd=0,
        padx=10,
        pady=5,
        width=width,
        font=(font_family, 9, "bold"),
        cursor="hand2",
    )

def toggle_pause():
    pause_state["paused"] = not pause_state["paused"]
    pause_btn.config(
        text="Tiep tuc | Resume" if pause_state["paused"] else "Tam ngung | Pause"
    )
    if pause_state["paused"]:
        status.config(text="Da tam ngung dem nguoc | Countdown paused")

default_button = None
for index, button in enumerate(payload["buttons"]):
    widget = make_btn(
        buttons,
        button["text"],
        lambda value=button["result"]: finish(value),
        button["bg"],
        button["fg"],
        button["width"],
    )
    widget.pack(side="left", padx=5)
    if index == 0:
        default_button = widget
pause_btn = make_btn(
    buttons,
    "Tam ngung | Pause",
    toggle_pause,
    "#F0AD4E",
    "#111827",
    14,
)
pause_btn.pack(side="left", padx=5)

default_result = payload["default_result"]
r.bind_all("<Return>", lambda _event: finish(default_result))
r.bind_all("<KP_Enter>", lambda _event: finish(default_result))
r.bind_all("<Escape>", lambda _event: finish(default_result))
r.protocol("WM_DELETE_WINDOW", lambda: finish(default_result))
try:
    r.update_idletasks()
    _set_passive_style()
    r.deiconify()
except Exception:
    pass
try:
    r.after(250, lambda: r.attributes("-topmost", False))
except Exception:
    pass
for _delay in (50, 300, 1200):
    try:
        r.after(_delay, _no_activate)
    except Exception:
        pass

def tick(remaining):
    remaining_state["value"] = int(remaining)
    if remaining_state["value"] <= 0:
        finish(default_result)
        return
    if pause_state["paused"]:
        r.after(1000, tick, remaining_state["value"])
        return
    status.config(text=payload["countdown_template"].format(seconds=remaining_state["value"]))
    r.after(1000, tick, remaining_state["value"] - 1)

tick(remaining_state["value"])
r.mainloop()
"""
    try:
        completed = subprocess.run(
            [_resolve_real_python_executable(), "-X", "utf8", "-c", code],
            capture_output=True,
            text=True,
            encoding="utf-8",
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        output = (completed.stdout or "").strip()
        if output:
            return output.splitlines()[-1].strip() or default_result
    except Exception:
        pass
    return default_result


def _show_popup(title: str, message: str, is_error: bool = False, wait: bool = False):
    """Hi?n th? popup th?ng b?o kh?ng block ti?n tr?nh ch?nh (fire-and-forget)."""
    import subprocess
    import sys

    safe_title, safe_message = _popup_with_english_fallback(title, message, is_error=is_error)
    mode = _popup_mode()
    if mode in {"log_only", "auto_default", "passive"}:
        logger.info(
            "[PopupBypass][%s][notify] title=%s | message=%s",
            mode,
            _popup_ascii_preview(safe_title),
            _popup_ascii_preview(safe_message)[:600],
        )
        return

    title_js = json.dumps(safe_title, ensure_ascii=False)
    message_js = json.dumps(safe_message, ensure_ascii=False)
    font_candidates_js = json.dumps(_popup_font_candidates(), ensure_ascii=False)
    fg = "#C62828" if is_error else "#1565C0"
    border = "#E7B8B8" if is_error else "#C9D7EE"
    badge = "ERR" if is_error else "INFO"
    accent = "#C62828" if is_error else "#1565C0"
    auto_timeout = _popup_auto_timeout_seconds()
    code = f"""import tkinter as tk
import tkinter.font as tkfont
r = tk.Tk()
try:
    r.withdraw()
except Exception:
    pass
r.title({title_js})
r.geometry("340x165+20+20")
r.minsize(300, 140)
def _set_passive_style():
    try:
        import ctypes
        GWL_EXSTYLE = -20
        WS_EX_TOOLWINDOW = 0x00000080
        WS_EX_NOACTIVATE = 0x08000000
        user32 = ctypes.windll.user32
        hwnd = int(r.winfo_id())
        ex_style = user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
        desired = ex_style | WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE
        if desired != ex_style:
            user32.SetWindowLongW(hwnd, GWL_EXSTYLE, desired)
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
            int(r.winfo_id()),
            0,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW,
        )
    except Exception:
        pass
try:
    r.attributes("-topmost", False)
except Exception:
    pass
r.protocol("WM_DELETE_WINDOW", r.destroy)
_families = {{str(name).strip().lower(): str(name) for name in tkfont.families(r)}}
font_family = "Arial"
for _candidate in {font_candidates_js}:
    _resolved = _families.get(str(_candidate).strip().lower())
    if _resolved:
        font_family = _resolved
        break
r.option_add("*Font", (font_family, 10))
r.configure(bg="#F3F6FA")
host = tk.Frame(r, bg="#F3F6FA", padx=12, pady=12)
host.pack(fill="both", expand=True)
card = tk.Frame(host, bg="white", highlightbackground="{border}", highlightthickness=1, bd=0)
card.pack(fill="both", expand=True)
accent = tk.Frame(card, bg="{accent}", width=8)
accent.pack(side="left", fill="y")
body = tk.Frame(card, bg="white", padx=12, pady=10)
body.pack(side="left", fill="both", expand=True)
top = tk.Frame(body, bg="white")
top.pack(fill="x")
tk.Label(top, text="{badge}", bg="{accent}", fg="white", padx=7, pady=2, font=(font_family, 8, "bold")).pack(side="left")
tk.Label(top, text={title_js}, font=(font_family, 10, "bold"), fg="{fg}", bg="white", wraplength=260, justify="left", anchor="w").pack(side="left", padx=(8, 0), fill="x", expand=True)
tk.Label(body, text={message_js}, justify="left", wraplength=280, font=(font_family, 10), fg="#1F2937", bg="white").pack(anchor="w", pady=(8, 8))
status = tk.Label(body, fg="#6B7280", bg="white", font=(font_family, 9, "bold"))
status.pack(anchor="w", pady=(0, 6))
btns = tk.Frame(body, bg="white")
btns.pack(fill="x", side="bottom")
pause_state = {{"paused": False}}
remaining_state = {{"value": {auto_timeout}}}

def make_btn(parent, text, command, bg, fg, width):
    border = bg if bg != "#FFFFFF" else "#CBD5E1"
    return tk.Button(
        parent,
        text=text,
        command=command,
        bg=bg,
        fg=fg,
        activebackground=bg,
        activeforeground=fg,
        highlightbackground=border,
        highlightcolor=border,
        highlightthickness=1,
        relief="flat",
        bd=0,
        padx=10,
        pady=5,
        width=width,
        font=(font_family, 9, "bold"),
        cursor="hand2",
    )

def toggle_pause():
    pause_state["paused"] = not pause_state["paused"]
    pause_btn.config(text="Tiep tuc | Resume" if pause_state["paused"] else "Tam ngung | Pause")
    if pause_state["paused"]:
        status.config(text="Da tam ngung dem nguoc | Countdown paused")

min_btn = make_btn(btns, "Thu gon", lambda: r.state("iconic"), "#FFFFFF", "#1F2937", 9)
min_btn.pack(side="left")
pause_btn = make_btn(btns, "Tam ngung | Pause", toggle_pause, "#F0AD4E", "#111827", 16)
pause_btn.pack(side="left", padx=6)
close_btn = make_btn(btns, "Dong", r.destroy, "#FFFFFF", "#1F2937", 9)
close_btn.pack(side="right")
r.bind_all("<Return>", lambda _event: r.destroy())
r.bind_all("<KP_Enter>", lambda _event: r.destroy())
r.bind_all("<Escape>", lambda _event: r.destroy())
try:
    r.update_idletasks()
    _set_passive_style()
    r.deiconify()
except Exception:
    pass
try:
    r.after(250, lambda: r.attributes("-topmost", False))
except Exception:
    pass
for _delay in (50, 300, 1200):
    try:
        r.after(_delay, _no_activate)
    except Exception:
        pass

def tick():
    if remaining_state["value"] <= 0:
        r.destroy()
        return
    if pause_state["paused"]:
        r.after(1000, tick)
        return
    status.config(text=f"Tu dong dong sau {{remaining_state['value']}}s | Auto close in {{remaining_state['value']}}s")
    remaining_state["value"] -= 1
    r.after(1000, tick)

tick()
r.mainloop()
"""
    try:
        proc = subprocess.Popen(
            [_resolve_real_python_executable(gui=True), "-X", "utf8", "-c", code],
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            close_fds=True,
        )
        if wait:
            proc.wait()
    except Exception:
        pass


def _owned_child_pids(parent_pid: int | None = None) -> list[int]:
    """Return descendant process ids created by this bot process on Windows."""
    if os.name != "nt":
        return []
    parent_pid = parent_pid or os.getpid()
    try:
        cmd = [
            "powershell",
            "-NoProfile",
            "-Command",
            (
                "$rows=Get-CimInstance Win32_Process | Select-Object ProcessId,ParentProcessId;"
                f"$todo=@({parent_pid}); $out=@(); "
                "while($todo.Count){"
                "$next=@(); foreach($p in $todo){"
                "$kids=$rows|Where-Object{$_.ParentProcessId -eq $p};"
                "foreach($k in $kids){$out+=$k.ProcessId; $next+=$k.ProcessId}"
                "}; $todo=$next"
                "}; $out -join ','"
            ),
        ]
        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=8,
            check=False,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        raw = (result.stdout or "").strip()
        if not raw:
            return []
        return [int(part) for part in raw.split(",") if part.strip().isdigit()]
    except Exception as exc:
        logger.debug("[Cleanup] Could not list child processes: %s", exc)
        return []


def _cleanup_owned_child_processes(label: str = "final") -> None:
    """Kill only descendants of this bot process, leaving user browsers alone."""
    for pid in sorted(set(_owned_child_pids()), reverse=True):
        if pid == os.getpid():
            continue
        try:
            subprocess.run(
                ["taskkill", "/PID", str(pid), "/T", "/F"],
                capture_output=True,
                text=True,
                timeout=8,
                check=False,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            logger.info("[Cleanup] %s stopped child process tree pid=%s", label, pid)
        except Exception as exc:
            logger.debug("[Cleanup] Could not stop child pid=%s: %s", pid, exc)


def _ask_scrollable_choice(
    title: str,
    prompt: str,
    options: list[tuple[str, str, str]],
    default_choice: str = "1",
    timeout_s: int = 10,
    window_size: str = "420x320",
) -> str:
    """Popup ch?n m?t option c? thanh cu?n v? Enter ch?t l?a ch?n m?c ??nh."""
    import tkinter as tk

    title = _repair_ui_text(title)
    prompt = _repair_ui_text(prompt)
    default_choice = str(default_choice)
    effective_timeout = _popup_auto_timeout_seconds()
    result = {"choice": None}

    def submit(choice: str) -> None:
        result["choice"] = str(choice)
        try:
            root.destroy()
        except Exception:
            pass

    try:
        root = tk.Tk()
    except Exception:
        return default_choice
    try:
        root.withdraw()
    except Exception:
        pass

    font_family = _apply_tk_window_defaults(root)
    root.title(title)
    root.geometry(window_size)
    root.minsize(360, 260)
    _make_tk_window_non_intrusive(root)

    shell = _build_popup_shell(
        root,
        font_family=font_family,
        title=title,
        subtitle=prompt,
        level="info",
        badge="CHON",
    )
    outer = shell["body"]
    palette = shell["palette"]

    canvas_frame = tk.Frame(outer, bg="white")
    canvas_frame.pack(fill="both", expand=True, pady=(6, 6))

    canvas = tk.Canvas(canvas_frame, bg="white", highlightthickness=0)
    scrollbar = tk.Scrollbar(canvas_frame, orient="vertical", command=canvas.yview)
    scrollable = tk.Frame(canvas, bg="white")

    scrollable.bind(
        "<Configure>",
        lambda _e: canvas.configure(scrollregion=canvas.bbox("all")),
    )

    canvas_window = canvas.create_window((0, 0), window=scrollable, anchor="nw")

    def _sync_canvas_width(event):
        canvas.itemconfigure(canvas_window, width=event.width)

    canvas.bind("<Configure>", _sync_canvas_width)
    canvas.configure(yscrollcommand=scrollbar.set)
    canvas.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")

    def _on_mousewheel(event):
        delta = 0
        if getattr(event, "delta", 0):
            delta = int(-1 * (event.delta / 120))
        elif getattr(event, "num", None) in (4, 5):
            delta = -1 if event.num == 4 else 1
        if delta:
            canvas.yview_scroll(delta, "units")

    root.bind_all("<MouseWheel>", _on_mousewheel)
    root.bind_all("<Button-4>", _on_mousewheel)
    root.bind_all("<Button-5>", _on_mousewheel)

    default_button = None
    for key, label, desc in options:
        safe_key = str(key)
        safe_label = _repair_ui_text(label)
        safe_desc = _repair_ui_text(desc)

        row = tk.Frame(
            scrollable,
            bg=palette["accent_soft"],
            highlightbackground=palette["border"],
            highlightthickness=1,
            bd=0,
            padx=6,
            pady=6,
        )
        row.pack(fill="x", pady=3)

        btn = _create_popup_button(
            row,
            text=f"{safe_key}. {safe_label}",
            command=lambda k=safe_key: submit(k),
            font_family=font_family,
            variant="secondary",
        )
        btn.configure(
            anchor="w",
            justify="left",
            wraplength=340,
            bg="white",
            activebackground="#F8FAFC",
            fg=palette["title"],
            highlightbackground=palette["border"],
            highlightcolor=palette["border"],
        )
        btn.pack(fill="x")
        if safe_key == default_choice:
            default_button = btn
        if len(safe_key) == 1:
            root.bind(safe_key, lambda _event, k=safe_key: submit(k))

        if safe_desc:
            tk.Label(
                row,
                text=safe_desc,
                font=(font_family, 9),
                fg=palette["muted"],
                bg=palette["accent_soft"],
                anchor="w",
                justify="left",
                wraplength=340,
            ).pack(fill="x", padx=4, pady=(4, 0))

    footer = tk.Frame(outer, bg="white")
    footer.pack(fill="x")

    countdown_label = tk.Label(
        footer,
        text=f"Tu dong chon mac dinh sau {effective_timeout}s. Nhan Enter de tiep tuc ngay.",
        font=(font_family, 9),
        fg=palette["muted"],
        bg="white",
        anchor="w",
        justify="left",
    )
    countdown_label.pack(side="left")

    footer_default_btn = _create_popup_button(
        footer,
        text="M?c ??nh (Enter)",
        command=lambda: submit(default_choice),
        font_family=font_family,
        variant="primary",
        width=14,
    )
    footer_default_btn.pack(side="right")
    pause_state = {"paused": False}

    def toggle_pause() -> None:
        pause_state["paused"] = not pause_state["paused"]
        pause_btn.configure(
            text="Tiep tuc | Resume" if pause_state["paused"] else "Tam ngung | Pause"
        )
        if pause_state["paused"]:
            countdown_label.configure(text="Da tam ngung dem nguoc | Countdown paused")

    pause_btn = _create_popup_button(
        footer,
        text="Tam ngung | Pause",
        command=toggle_pause,
        font_family=font_family,
        variant="warning",
        width=16,
    )
    pause_btn.pack(side="right", padx=(0, 6))
    if default_button is None:
        default_button = footer_default_btn

    root.bind_all("<Return>", lambda _event: submit(default_choice))
    root.bind_all("<KP_Enter>", lambda _event: submit(default_choice))
    root.bind_all("<Escape>", lambda _event: submit(default_choice))
    root.protocol("WM_DELETE_WINDOW", lambda: submit(default_choice))
    try:
        root.update_idletasks()
        root.deiconify()
    except Exception:
        pass

    def auto_close(remaining: int = effective_timeout):
        if result["choice"] is None:
            if remaining <= 0:
                submit(default_choice)
                return
            if pause_state["paused"]:
                root.after(1000, auto_close, remaining)
                return
            countdown_label.configure(
                text=f"Tu dong chon mac dinh sau {remaining}s. Nhan Enter de tiep tuc ngay."
            )
            root.after(1000, auto_close, remaining - 1)

    root.after(0, auto_close, effective_timeout)
    try:
        root.mainloop()
    finally:
        try:
            root.unbind_all("<MouseWheel>")
            root.unbind_all("<Button-4>")
            root.unbind_all("<Button-5>")
        except Exception:
            pass
    return result["choice"] or default_choice


def _ask_scrollable_multi_choice(
    *,
    title: str,
    prompt: str,
    options: list[tuple[str, str, str]],
    default_choices: list[str] | tuple[str, ...] | set[str] | None = None,
    timeout_s: int = 10,
    window_size: str = "520x420",
) -> list[str]:
    """Passive multi-select popup with checkbox choices and Enter-to-confirm behavior."""
    import tkinter as tk

    title = _repair_ui_text(title)
    prompt = _repair_ui_text(prompt)
    default_keys = [str(x) for x in (default_choices or ["1"])]
    effective_timeout = _popup_auto_timeout_seconds()
    result: dict[str, list[str] | None] = {"choices": None}

    try:
        root = tk.Tk()
    except Exception:
        return default_keys
    try:
        root.withdraw()
    except Exception:
        pass

    font_family = _apply_tk_window_defaults(root)
    root.title(title)
    root.geometry(window_size)
    root.minsize(420, 320)
    _make_tk_window_non_intrusive(root)

    shell = _build_popup_shell(
        root,
        font_family=font_family,
        title=title,
        subtitle=prompt,
        level="info",
        badge="CHON",
    )
    outer = shell["body"]
    palette = shell["palette"]

    vars_by_key: dict[str, tk.BooleanVar] = {}

    canvas_frame = tk.Frame(outer, bg="white")
    canvas_frame.pack(fill="both", expand=True, pady=(6, 6))

    canvas = tk.Canvas(canvas_frame, bg="white", highlightthickness=0)
    scrollbar = tk.Scrollbar(canvas_frame, orient="vertical", command=canvas.yview)
    scrollable = tk.Frame(canvas, bg="white")

    scrollable.bind(
        "<Configure>",
        lambda _e: canvas.configure(scrollregion=canvas.bbox("all")),
    )

    canvas_window = canvas.create_window((0, 0), window=scrollable, anchor="nw")

    def _sync_canvas_width(event):
        canvas.itemconfigure(canvas_window, width=event.width)

    canvas.bind("<Configure>", _sync_canvas_width)
    canvas.configure(yscrollcommand=scrollbar.set)
    canvas.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")

    def _on_mousewheel(event):
        delta = 0
        if getattr(event, "delta", 0):
            delta = int(-1 * (event.delta / 120))
        elif getattr(event, "num", None) in (4, 5):
            delta = -1 if event.num == 4 else 1
        if delta:
            canvas.yview_scroll(delta, "units")

    root.bind_all("<MouseWheel>", _on_mousewheel)
    root.bind_all("<Button-4>", _on_mousewheel)
    root.bind_all("<Button-5>", _on_mousewheel)

    def _current_choices() -> list[str]:
        picked = [key for key, var in vars_by_key.items() if bool(var.get())]
        return picked or list(default_keys)

    def submit_current() -> None:
        result["choices"] = _current_choices()
        try:
            root.destroy()
        except Exception:
            pass

    def set_all(value: bool) -> None:
        for var in vars_by_key.values():
            var.set(bool(value))

    for key, label, desc in options:
        safe_key = str(key)
        safe_label = _repair_ui_text(label)
        safe_desc = _repair_ui_text(desc)

        row = tk.Frame(
            scrollable,
            bg=palette["accent_soft"],
            highlightbackground=palette["border"],
            highlightthickness=1,
            bd=0,
            padx=6,
            pady=6,
        )
        row.pack(fill="x", pady=3)

        var = tk.BooleanVar(value=safe_key in default_keys)
        vars_by_key[safe_key] = var
        chk = tk.Checkbutton(
            row,
            text=f"{safe_key}. {safe_label}",
            variable=var,
            onvalue=True,
            offvalue=False,
            anchor="w",
            justify="left",
            wraplength=380,
            bg="white",
            activebackground="white",
            fg=palette["title"],
            selectcolor="white",
            font=(font_family, 10, "bold"),
            padx=6,
            pady=4,
            highlightthickness=0,
            bd=0,
        )
        chk.pack(fill="x")
        if len(safe_key) == 1 and safe_key.isdigit():
            root.bind(
                safe_key,
                lambda _event, k=safe_key: vars_by_key[k].set(not bool(vars_by_key[k].get())),
            )

        if safe_desc:
            tk.Label(
                row,
                text=safe_desc,
                font=(font_family, 9),
                fg=palette["muted"],
                bg=palette["accent_soft"],
                anchor="w",
                justify="left",
                wraplength=380,
            ).pack(fill="x", padx=4, pady=(4, 0))

    footer = tk.Frame(outer, bg="white")
    footer.pack(fill="x")

    countdown_label = tk.Label(
        footer,
        text=f"Tu dong chay voi lua chon hien tai sau {effective_timeout}s. Nhan Enter de xac nhan ngay.",
        font=(font_family, 9),
        fg=palette["muted"],
        bg="white",
        anchor="w",
        justify="left",
    )
    countdown_label.pack(side="left")

    confirm_btn = _create_popup_button(
        footer,
        text="Chay ngay | Run",
        command=submit_current,
        font_family=font_family,
        variant="primary",
        width=14,
    )
    confirm_btn.pack(side="right")

    select_all_btn = _create_popup_button(
        footer,
        text="Chon tat ca",
        command=lambda: set_all(True),
        font_family=font_family,
        variant="secondary",
        width=12,
    )
    select_all_btn.pack(side="right", padx=(0, 6))

    pause_state = {"paused": False}

    def toggle_pause() -> None:
        pause_state["paused"] = not pause_state["paused"]
        pause_btn.configure(
            text="Tiep tuc | Resume" if pause_state["paused"] else "Tam ngung | Pause"
        )
        if pause_state["paused"]:
            countdown_label.configure(text="Da tam ngung dem nguoc | Countdown paused")

    pause_btn = _create_popup_button(
        footer,
        text="Tam ngung | Pause",
        command=toggle_pause,
        font_family=font_family,
        variant="warning",
        width=16,
    )
    pause_btn.pack(side="right", padx=(0, 6))

    root.bind_all("<Return>", lambda _event: submit_current())
    root.bind_all("<KP_Enter>", lambda _event: submit_current())
    root.bind_all("<Escape>", lambda _event: submit_current())
    root.protocol("WM_DELETE_WINDOW", submit_current)
    try:
        root.update_idletasks()
        root.deiconify()
    except Exception:
        pass

    def auto_close(remaining: int = effective_timeout):
        if result["choices"] is None:
            if remaining <= 0:
                submit_current()
                return
            if pause_state["paused"]:
                root.after(1000, auto_close, remaining)
                return
            countdown_label.configure(
                text=f"Tu dong chay voi lua chon hien tai sau {remaining}s. Nhan Enter de xac nhan ngay."
            )
            root.after(1000, auto_close, remaining - 1)

    root.after(0, auto_close, effective_timeout)
    try:
        root.mainloop()
    finally:
        try:
            root.unbind_all("<MouseWheel>")
            root.unbind_all("<Button-4>")
            root.unbind_all("<Button-5>")
        except Exception:
            pass
    return result["choices"] or list(default_keys)


def _prompt_download_confirmation_choice(timeout_s: int = 10) -> str:
    """Show a compact non-focus-stealing chooser before physical download starts."""
    env_choice = str(os.environ.get("STC_DOWNLOAD_CHOICE", "") or "").strip()
    if env_choice in {"1", "2", "3"}:
        logger.info("[PopupBypass][env][download_confirm] choice=%s", env_choice)
        return env_choice
    mode = _popup_mode()
    if "--detached" in sys.argv or mode in {"log_only", "auto_default", "passive"}:
        logger.info(
            "[PopupBypass][%s][download_confirm] default=1",
            "detached" if "--detached" in sys.argv else mode,
        )
        return "1"

    return _ask_scrollable_choice(
        title="Xac nhan tai file | Confirm download",
        prompt=(
            "Da luu file Excel. Chon cach xu ly cho buoc tai file.\n"
            "Excel has been saved. Choose what to do for the download step."
        ),
        options=[
            (
                "1",
                "Tiep tuc tai file (mac dinh) | Continue download (default)",
                "Bot bat dau tai file vat ly ngay sau 10s neu ban khong thao tac.",
            ),
            (
                "2",
                "Chi luu Excel, bo qua download | Save Excel only, skip download",
                "Dung o day nhung giu file Excel/report da xuat. Co the chay lai download sau.",
            ),
            (
                "3",
                "Dung task | Stop task",
                "Dung luon phien hien tai sau khi da xuat Excel. Khong vao phase download.",
            ),
        ],
        default_choice="1",
        timeout_s=timeout_s,
        window_size="470x320",
    )


def _prompt_output_root_choice(default_path: str, timeout_s: int = 10) -> str:
    """H?i nhanh th? m?c g?c l?u k?t qu? tr??c khi task b?t ??u."""
    import tkinter as tk
    from tkinter import filedialog

    default_path = os.path.abspath(str(default_path or "").strip() or os.getcwd())
    effective_timeout = _popup_auto_timeout_seconds()
    result = {"path": default_path, "done": False}

    try:
        root = tk.Tk()
    except Exception:
        return default_path
    try:
        root.withdraw()
    except Exception:
        pass

    font_family = _apply_tk_window_defaults(root)
    root.title("STC Output Root")
    root.geometry("520x220+20+20")
    root.minsize(460, 200)
    _make_tk_window_non_intrusive(root)

    shell = _build_popup_shell(
        root,
        font_family=font_family,
        title="STC Output Root",
        subtitle=(
            "Ch?n th? m?c g?c l?u to?n b? k?t qu? c?a task.\n"
            "Nhan Enter de dung duong dan mac dinh, hoac bam Browse neu muon doi."
        ),
        level="info",
        badge="PATH",
    )
    outer = shell["body"]
    palette = shell["palette"]

    path_var = tk.StringVar(value=default_path)
    status_var = tk.StringVar()

    entry_frame = tk.Frame(outer, bg="white")
    entry_frame.pack(fill="x", pady=(0, 6))

    tk.Label(
        entry_frame,
        text="M?c ??nh:",
        bg="white",
        anchor="w",
        width=10,
    ).pack(side="left")

    entry = _create_popup_entry(
        entry_frame,
        font_family=font_family,
        textvariable=path_var,
        width=52,
    )
    entry.pack(side="left", fill="x", expand=True)

    def finish(path: str) -> None:
        result["path"] = os.path.abspath(str(path or default_path).strip() or default_path)
        result["done"] = True
        try:
            root.destroy()
        except Exception:
            pass

    def accept_default(_event=None) -> None:
        finish(default_path)

    def browse() -> None:
        initial_dir = path_var.get().strip() or default_path or os.getcwd()
        if initial_dir and not os.path.isdir(initial_dir):
            initial_dir = os.path.dirname(initial_dir) or os.getcwd()
        chosen = filedialog.askdirectory(
            parent=root,
            title="Choose output root folder",
            initialdir=initial_dir or os.getcwd(),
        )
        if chosen:
            path_var.set(chosen)
            finish(chosen)

    button_row = tk.Frame(outer, bg="white")
    button_row.pack(fill="x", pady=(2, 6))

    default_button = _create_popup_button(
        button_row,
        text="1. M?c ??nh",
        command=accept_default,
        font_family=font_family,
        variant="primary",
        width=12,
    )
    default_button.pack(side="left", padx=(0, 8))
    browse_btn = _create_popup_button(
        button_row,
        text="2. Browse",
        command=browse,
        font_family=font_family,
        variant="secondary",
        width=12,
    )
    browse_btn.pack(side="left")
    pause_state = {"paused": False}

    def toggle_pause() -> None:
        pause_state["paused"] = not pause_state["paused"]
        pause_btn.configure(
            text="Tiep tuc | Resume" if pause_state["paused"] else "Tam ngung | Pause"
        )
        if pause_state["paused"]:
            status_var.set("Da tam ngung dem nguoc | Countdown paused")

    pause_btn = _create_popup_button(
        button_row,
        text="Tam ngung | Pause",
        command=toggle_pause,
        font_family=font_family,
        variant="warning",
        width=16,
    )
    pause_btn.pack(side="left", padx=(8, 0))

    tk.Label(
        outer,
        textvariable=status_var,
        font=(font_family, 10),
        fg=palette["muted"],
        bg="white",
        anchor="w",
        justify="left",
        wraplength=470,
    ).pack(fill="x", pady=(4, 0))

    root.bind_all("<Return>", accept_default)
    root.bind_all("<KP_Enter>", accept_default)
    root.bind_all("<Escape>", accept_default)
    root.protocol("WM_DELETE_WINDOW", accept_default)
    try:
        root.update_idletasks()
        root.deiconify()
    except Exception:
        pass

    def tick(remaining: int) -> None:
        if result["done"]:
            return
        if remaining <= 0:
            accept_default()
            return
        if pause_state["paused"]:
            root.after(1000, tick, remaining)
            return
        status_var.set(
            f"Tu dong dung duong dan mac dinh sau {remaining}s. Nhan Enter de tiep tuc ngay."
        )
        root.after(1000, tick, remaining - 1)

    root.after(0, tick, max(1, int(effective_timeout)))
    try:
        root.mainloop()
    except Exception:
        return default_path

    return result["path"] or default_path


def _resolve_output_root_path(
    *,
    runtime_output_root: str,
    saved_output_root: str,
    download_cfg: dict,
    excel_cfg: dict,
    work_dir: str,
) -> str:
    """
    Resolve the shared output root for Excel, log, and yearly download folders.

    Priority:
    1. Runtime prompt override.
    2. Last saved global output path.
    3. Config output_root / storage_root / legacy fallbacks.
    4. Local task default under stc_work/processed.
    """
    default_path = os.path.join(work_dir, "processed")
    placeholder_paths = {
        ".",
        "./",
        ".\\",
        "./output",
        ".\\output",
        "output",
        "./downloads",
        ".\\downloads",
        "downloads",
    }
    layout_rules = _load_runtime_rules().get("output_layout", {})
    runtime_rule_output_root = ""
    if isinstance(layout_rules, dict):
        runtime_rule_output_root = _render_runtime_path_template(
            layout_rules.get("output_root_path"),
            _build_runtime_rule_tokens(now=datetime.now()),
        )
    candidates = [
        runtime_output_root,
        runtime_rule_output_root,
        saved_output_root,
        download_cfg.get("output_root"),
        download_cfg.get("storage_root"),
        download_cfg.get("final_dir"),
        excel_cfg.get("output_root"),
        excel_cfg.get("storage_root"),
        download_cfg.get("download_dir"),
        excel_cfg.get("output_dir"),
    ]
    for raw in candidates:
        text = str(raw or "").strip()
        if not text:
            continue
        if _is_legacy_placeholder_path(text, placeholder_paths):
            continue
        return _ensure_output_container(_resolve_task_path(text, work_dir, default_path))
    return _ensure_output_container(os.path.abspath(default_path))


def _ensure_output_container(path: str) -> str:
    """Ensure all generated Excel/log/download artifacts live under VBSTC_PORTAL."""
    resolved = os.path.abspath(str(path or "").strip() or os.getcwd())
    basename = os.path.basename(os.path.normpath(resolved))
    if basename.lower() == OUTPUT_CONTAINER_NAME.lower():
        return resolved
    if basename.lower() in {name.lower() for name in LEGACY_OUTPUT_CONTAINER_NAMES}:
        return os.path.join(os.path.dirname(resolved), OUTPUT_CONTAINER_NAME)
    return os.path.join(resolved, OUTPUT_CONTAINER_NAME)


def _browser_state_path(work_dir: str, portal: dict, browser_type: str) -> str:
    raw_key = "|".join(
        [
            str(portal.get("key", "")),
            str(portal.get("name", "")),
            str(portal.get("url", "")),
            str(browser_type or "chromium"),
        ]
    )
    digest = hashlib.sha1(raw_key.encode("utf-8", errors="ignore")).hexdigest()[:16]
    state_dir = os.path.join(work_dir, ".browser_state")
    os.makedirs(state_dir, exist_ok=True)
    return os.path.join(state_dir, f"stc_{digest}.json")


def _quarantine_browser_state_file(path: str) -> str | None:
    try:
        if not path or not os.path.exists(path):
            return None
        base, ext = os.path.splitext(path)
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        quarantined = f"{base}.invalid-{stamp}{ext or '.json'}"
        os.replace(path, quarantined)
        return quarantined
    except Exception:
        return None


async def _wait_for_portal_credentials(
    *,
    page=None,
    selected_portal: dict,
    stc_cfg: dict,
    normalize_profiles,
    timeout_s: int = 300,
    poll_s: int = 5,
) -> tuple[dict, dict, bool]:
    """Wait for popup/config credentials or for the user to finish manual web login."""
    config_path = resolve_config_path()
    deadline = time.monotonic() + max(1, timeout_s)
    selected_key = str(selected_portal.get("key", "")).strip()
    selected_name = str(selected_portal.get("name", "")).strip()
    last_notice = 0.0
    popup_result, close_popup = _start_credentials_popup(
        selected_portal=selected_portal,
        config_path=str(config_path),
        timeout_s=timeout_s,
    )

    notify_user(
        f"Thiáº¿u username/password. Bot chá» tá»‘i Ä‘a {timeout_s // 60} phÃºt: nháº­p popup, sá»­a config, hoáº·c Ä‘Äƒng nháº­p trá»±c tiáº¿p trÃªn web.",
        "WARNING",
    )

    try:
        while time.monotonic() < deadline:
            if popup_result.get("done"):
                username = str(popup_result.get("username", "")).strip()
                password = str(popup_result.get("password", "")).strip()
                if username and password:
                    refreshed_profile = dict(selected_portal)
                    refreshed_profile["username"] = username
                    refreshed_profile["password"] = password
                    notify_user(
                        "ÄÃ£ nháº­n username/password tá»« popup. Tiáº¿p tá»¥c cháº¡y task.",
                        "SUCCESS",
                    )
                    return stc_cfg, refreshed_profile, False

            if page is not None and await _page_looks_logged_in(page):
                notify_user(
                    "PhÃ¡t hiá»‡n ngÆ°á»i dÃ¹ng Ä‘Ã£ Ä‘Äƒng nháº­p trá»±c tiáº¿p trÃªn web. Tiáº¿p tá»¥c flow.",
                    "SUCCESS",
                )
                return stc_cfg, dict(selected_portal), True

            try:
                refreshed_config = load_config()
                refreshed_stc = refreshed_config.get("stc_portal", {})
                if not isinstance(refreshed_stc, dict):
                    refreshed_stc = {}
                profiles = normalize_profiles(refreshed_stc)

                refreshed_profile = None
                for profile in profiles:
                    if selected_key and str(profile.get("key", "")).strip() == selected_key:
                        refreshed_profile = profile
                        break
                if refreshed_profile is None and selected_name:
                    for profile in profiles:
                        if str(profile.get("name", "")).strip() == selected_name:
                            refreshed_profile = profile
                            break
                if refreshed_profile is None and profiles:
                    refreshed_profile = profiles[0]

                username = str(
                    (refreshed_profile or {}).get("username") or refreshed_stc.get("username", "")
                ).strip()
                password = str(
                    (refreshed_profile or {}).get("password") or refreshed_stc.get("password", "")
                ).strip()
                if username and password:
                    refreshed_profile = dict(refreshed_profile or selected_portal)
                    refreshed_profile["username"] = username
                    refreshed_profile["password"] = password
                    notify_user(
                        "ÄÃ£ phÃ¡t hiá»‡n username/password trong config. Tiáº¿p tá»¥c cháº¡y task.",
                        "SUCCESS",
                    )
                    return refreshed_stc, refreshed_profile, False
            except Exception as exc:
                logger.warning("[Config] KhÃ´ng reload Ä‘Æ°á»£c credential: %s", exc)

            now = time.monotonic()
            if now - last_notice >= 30:
                remaining = max(0, int(deadline - now))
                notify_user(
                    f"Äang chá» credential/manual login... cÃ²n khoáº£ng {remaining}s", "INFO"
                )
                last_notice = now
            await asyncio.sleep(max(1, poll_s))
    finally:
        close_popup()

    raise RuntimeError(
        f"Missing username/password in config after waiting {timeout_s}s: {config_path}"
    )


def _start_credentials_popup(*, selected_portal: dict, config_path: str, timeout_s: int = 300):
    """Start a small Tk credential popup in a daemon thread and return its shared result."""
    if "--detached" in sys.argv or _popup_mode() in {"passive", "log_only", "auto_default"}:
        logger.info(
            "[CredentialPopup] bypassed in detached/passive mode; wait for manual login or config update instead."
        )
        return {"done": False, "username": "", "password": ""}, (lambda: None)

    import threading
    import tkinter as tk

    result = {"done": False, "username": "", "password": ""}
    stop_event = threading.Event()

    def _run_popup() -> None:
        try:
            root = tk.Tk()
            try:
                root.withdraw()
            except Exception:
                pass
            font_family = _apply_tk_window_defaults(root)
            root.title("STC Login")
            root.geometry("430x290+20+20")
            root.minsize(390, 250)
            _make_tk_window_non_intrusive(root)

            shell = _build_popup_shell(
                root,
                font_family=font_family,
                title="STC Login",
                subtitle=(
                    "Missing username/password.\n"
                    "Enter credentials below, or login directly on the web page and the bot will continue."
                ),
                level="warning",
                badge="LOGIN",
            )
            frame = shell["body"]
            palette = shell["palette"]

            tk.Label(
                frame,
                text=f"Portal: {_repair_ui_text(selected_portal.get('name', ''))}",
                wraplength=360,
                justify="left",
                anchor="w",
                bg="white",
                fg=palette["text"],
                font=(font_family, 9, "bold"),
            ).pack(anchor="w", pady=(8, 0))
            tk.Label(
                frame,
                text=f"Config: {_repair_ui_text(config_path)}",
                wraplength=360,
                justify="left",
                anchor="w",
                bg="white",
                fg=palette["muted"],
                font=(font_family, 9),
            ).pack(anchor="w", pady=(2, 8))

            username_var = tk.StringVar(value=str(selected_portal.get("username", "") or ""))
            password_var = tk.StringVar()

            row_user = tk.Frame(frame, bg="white")
            row_user.pack(fill="x", pady=3)
            tk.Label(row_user, text="Username", width=10, anchor="w", bg="white").pack(side="left")
            user_entry = _create_popup_entry(
                row_user,
                font_family=font_family,
                textvariable=username_var,
            )
            user_entry.pack(side="left", fill="x", expand=True)

            row_pass = tk.Frame(frame, bg="white")
            row_pass.pack(fill="x", pady=3)
            tk.Label(row_pass, text="Password", width=10, anchor="w", bg="white").pack(side="left")
            pass_entry = _create_popup_entry(
                row_pass,
                font_family=font_family,
                textvariable=password_var,
                show="*",
            )
            pass_entry.pack(side="left", fill="x", expand=True)

            status_var = tk.StringVar(value=f"Auto-close after {timeout_s}s if no input.")
            tk.Label(
                frame,
                textvariable=status_var,
                wraplength=360,
                justify="left",
                anchor="w",
                bg="white",
                fg=palette["muted"],
                font=(font_family, 9),
            ).pack(anchor="w", pady=(8, 6))

            def close_popup() -> None:
                stop_event.set()
                try:
                    root.destroy()
                except Exception:
                    pass

            def submit(_event=None):
                result["username"] = username_var.get().strip()
                result["password"] = password_var.get().strip()
                if result["username"] and result["password"]:
                    result["done"] = True
                    close_popup()
                else:
                    status_var.set("Please input both username and password.")

            button_row = tk.Frame(frame, bg="white")
            button_row.pack(fill="x")
            submit_button = _create_popup_button(
                button_row,
                text="Continue (Enter)",
                command=submit,
                font_family=font_family,
                variant="primary",
                width=18,
            )
            submit_button.pack(side="left")
            close_button = _create_popup_button(
                button_row,
                text="Close",
                command=close_popup,
                font_family=font_family,
                variant="secondary",
                width=12,
            )
            close_button.pack(side="left", padx=(8, 0))
            root.bind_all("<Return>", submit)
            root.bind_all("<KP_Enter>", submit)
            root.bind_all("<Escape>", lambda _event: close_popup())
            root.protocol("WM_DELETE_WINDOW", close_popup)
            try:
                root.update_idletasks()
                root.deiconify()
            except Exception:
                pass
            started = time.monotonic()

            def tick():
                if stop_event.is_set():
                    try:
                        root.destroy()
                    except Exception:
                        pass
                    return
                remaining = int(max(0, timeout_s - (time.monotonic() - started)))
                status_var.set(
                    f"{remaining}s remaining. You can login directly on web and bot will continue."
                )
                if remaining <= 0:
                    close_popup()
                    return
                root.after(500, tick)

            root.after(500, tick)
            root.mainloop()
        except Exception as exc:
            logger.warning("[CredentialPopup] Kh?ng m? ???c popup nh?p credential: %s", exc)

    thread = threading.Thread(target=_run_popup, name="stc-credential-popup", daemon=True)
    thread.start()
    return result, stop_event.set


async def _page_looks_logged_in(page) -> bool:
    """Best-effort check that the user manually completed login in the visible browser."""
    if not _browser_alive(page):
        return False
    try:
        password_box = page.locator("input#passWord, input[type='password']").first
        if await password_box.count() > 0 and await password_box.is_visible(timeout=500):
            return False
    except Exception:
        pass

    try:
        body_text = await page.locator("body").inner_text(timeout=1500)
    except Exception:
        body_text = ""

    normalized = (body_text or "").lower()
    login_markers = ("Ä‘Äƒng nháº­p", "dang nhap", "username", "password")
    app_markers = (
        "vÄƒn báº£n",
        "van ban",
        "Ä‘Äƒng xuáº¥t",
        "dang xuat",
        "logout",
        "há»“ sÆ¡",
        "ho so",
    )
    if any(marker in normalized for marker in login_markers):
        return False
    if any(marker in normalized for marker in app_markers):
        return True

    try:
        url = str(page.url or "").lower()
        return "login" not in url and "dangnhap" not in url and "logon" not in url
    except Exception:
        return False


async def _block_noise(route) -> None:
    """
    Block only heavyweight media by default.
    Keep image/css/font visible so the user can supervise Chromium safely.
    HTML, JS, XHR/fetch vÃ¡ÂºÂ«n Ã„â€˜i qua bÃƒÂ¬nh thÃ†Â°Ã¡Â»Âng.
    """
    if route.request.resource_type in _BLOCKED_RESOURCES:
        await route.abort()
    else:
        await route.continue_()


async def _minimize_new_page(new_page, *, force: bool = False) -> None:
    """Best-effort browser minimize to avoid focus stealing/flicker."""
    if not bool(getattr(builtins, "stc_auto_minimize_browser", True)):
        return

    # In detached live-monitor mode, minimize once at startup (or forced popup/open)
    # and let operators manually restore the main window when they want to observe.
    if (
        bool(getattr(builtins, "stc_detached_live_monitor", False))
        and not force
        and bool(getattr(builtins, "stc_browser_minimized_once", False))
    ):
        return

    _arm_browser_passive_guard()

    now = time.monotonic()
    last_ts = float(getattr(builtins, "stc_last_browser_minimize_ts", 0.0) or 0.0)
    if not force and (now - last_ts) < _BROWSER_MINIMIZE_THROTTLE_SEC:
        return

    try:
        client = await new_page.context.new_cdp_session(new_page)
        info = await client.send("Browser.getWindowForTarget")
        bounds = (info or {}).get("bounds", {}) if isinstance(info, dict) else {}
        window_state = str(bounds.get("windowState", "") or "").lower()
        if window_state == "minimized":
            setattr(builtins, "stc_browser_minimized_once", True)
            setattr(builtins, "stc_last_browser_minimize_ts", now)
            return
        await client.send(
            "Browser.setWindowBounds",
            {"windowId": info["windowId"], "bounds": {"windowState": "minimized"}},
        )
        setattr(builtins, "stc_browser_minimized_once", True)
        setattr(builtins, "stc_last_browser_minimize_ts", now)
    except Exception:
        # CDP may be unavailable depending on channel/platform; skip safely.
        pass


async def _close_spurious_startup_pages(page) -> int:
    """
    Close blank browser-level startup pages such as 'New Tab' that appear in
    headed Chromium/Chrome sessions before the real task page is ready.
    """
    blank_urls = {
        "",
        "about:blank",
        "chrome://newtab/",
        "chrome://new-tab-page/",
        "edge://newtab/",
    }
    try:
        client = await page.context.new_cdp_session(page)
        current_info = await client.send("Target.getTargetInfo")
        current_target_id = (
            str((current_info or {}).get("targetInfo", {}).get("targetId", "") or "").strip()
        )
        targets = await client.send("Target.getTargets")
        target_infos = list((targets or {}).get("targetInfos", []) or [])
        closed = 0
        for info in target_infos:
            if not isinstance(info, dict):
                continue
            if str(info.get("type", "") or "").lower() != "page":
                continue
            target_id = str(info.get("targetId", "") or "").strip()
            if not target_id or target_id == current_target_id:
                continue
            title_text = str(info.get("title", "") or "").strip().lower()
            url_text = str(info.get("url", "") or "").strip().lower()
            looks_blank = (url_text in blank_urls) or ("new tab" in title_text)
            if not looks_blank:
                continue
            try:
                result = await client.send("Target.closeTarget", {"targetId": target_id})
                if bool((result or {}).get("success", True)):
                    closed += 1
            except Exception:
                continue
        if closed:
            logger.info("[BrowserGuard] Closed %s spurious startup page(s).", closed)
        return closed
    except Exception:
        return 0


class PassiveBrowserGuard:
    """Keep the automation browser minimized without touching user Chrome."""

    def __init__(
        self,
        browser_pid: int,
        *,
        poll_interval_sec: float = _BROWSER_PASSIVE_GUARD_POLL_SEC,
        arm_window_sec: float = _BROWSER_PASSIVE_GUARD_ARM_SEC,
    ) -> None:
        self.browser_pid = int(browser_pid or 0)
        self.poll_interval_sec = max(0.1, float(poll_interval_sec or _BROWSER_PASSIVE_GUARD_POLL_SEC))
        self.arm_window_sec = max(1.0, float(arm_window_sec or _BROWSER_PASSIVE_GUARD_ARM_SEC))
        self._stop_event = threading.Event()
        self._lock = threading.Lock()
        self._thread: Optional[threading.Thread] = None
        self._armed_until = 0.0
        self._seen_hwnds: dict[int, float] = {}

    def start(self) -> None:
        if os.name != "nt" or self.browser_pid <= 0 or self._thread is not None:
            return
        self.arm()
        self._thread = threading.Thread(
            target=self._run,
            name=f"STCPassiveBrowserGuard-{self.browser_pid}",
            daemon=True,
        )
        self._thread.start()

    def arm(self, duration: Optional[float] = None) -> None:
        ttl = max(1.0, float(duration or self.arm_window_sec))
        deadline = time.monotonic() + ttl
        with self._lock:
            if deadline > self._armed_until:
                self._armed_until = deadline

    def stop(self) -> None:
        self._stop_event.set()
        thread = self._thread
        if thread is not None and thread.is_alive() and thread is not threading.current_thread():
            thread.join(timeout=1.5)
        self._thread = None

    def _is_armed(self) -> bool:
        with self._lock:
            return time.monotonic() < self._armed_until

    def _run(self) -> None:
        while not self._stop_event.is_set():
            try:
                self._tick()
            except Exception:
                pass
            self._stop_event.wait(self.poll_interval_sec)

    def _tick(self) -> None:
        hwnds = self._enum_windows_for_pid(self.browser_pid)
        if not hwnds:
            return

        now = time.monotonic()
        armed = self._is_armed()
        foreground_hwnd = self._foreground_window()
        live_hwnds = set(hwnds)

        for hwnd in hwnds:
            first_seen = hwnd not in self._seen_hwnds
            self._seen_hwnds[hwnd] = now
            if armed or first_seen:
                self._keep_window_passive(
                    hwnd,
                    foreground=(foreground_hwnd == hwnd),
                    first_seen=first_seen,
                )

        stale_hwnds = [hwnd for hwnd, seen_at in self._seen_hwnds.items() if hwnd not in live_hwnds and (now - seen_at) > 10.0]
        for hwnd in stale_hwnds:
            self._seen_hwnds.pop(hwnd, None)

    @staticmethod
    def _foreground_window() -> int:
        if os.name != "nt":
            return 0
        try:
            import ctypes

            return int(ctypes.windll.user32.GetForegroundWindow() or 0)
        except Exception:
            return 0

    @staticmethod
    def _enum_windows_for_pid(browser_pid: int) -> list[int]:
        if os.name != "nt" or browser_pid <= 0:
            return []
        try:
            import ctypes
            from ctypes import wintypes

            user32 = ctypes.windll.user32
            hwnds: list[int] = []
            enum_proc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

            @enum_proc
            def _callback(hwnd, _lparam):
                try:
                    if not user32.IsWindow(hwnd):
                        return True
                    pid = wintypes.DWORD()
                    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                    if int(pid.value or 0) != browser_pid:
                        return True
                    if not user32.IsWindowVisible(hwnd) and not user32.IsIconic(hwnd):
                        return True
                    hwnds.append(int(hwnd))
                except Exception:
                    return True
                return True

            user32.EnumWindows(_callback, 0)
            return hwnds
        except Exception:
            return []

    @staticmethod
    def _keep_window_passive(hwnd: int, *, foreground: bool, first_seen: bool) -> None:
        if os.name != "nt" or hwnd <= 0:
            return
        try:
            import ctypes

            user32 = ctypes.windll.user32
            SW_SHOWMINNOACTIVE = 7
            SWP_NOSIZE = 0x0001
            SWP_NOMOVE = 0x0002
            SWP_NOZORDER = 0x0004
            SWP_NOACTIVATE = 0x0010
            SWP_ASYNCWINDOWPOS = 0x4000
            flags = SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS

            if foreground or first_seen or not bool(user32.IsIconic(hwnd)):
                user32.ShowWindowAsync(hwnd, SW_SHOWMINNOACTIVE)
            user32.SetWindowPos(hwnd, 0, 0, 0, 0, 0, flags)
        except Exception:
            pass


def _get_browser_passive_guard() -> Optional[PassiveBrowserGuard]:
    guard = getattr(builtins, "stc_browser_passive_guard", None)
    return guard if isinstance(guard, PassiveBrowserGuard) else None


def _arm_browser_passive_guard(duration: Optional[float] = None) -> None:
    guard = _get_browser_passive_guard()
    if guard is None:
        return
    try:
        guard.arm(duration=duration)
    except Exception:
        pass


def _stop_passive_browser_guard() -> None:
    guard = _get_browser_passive_guard()
    setattr(builtins, "stc_browser_passive_guard", None)
    if guard is None:
        return
    try:
        guard.stop()
    except Exception:
        pass


def _windows_process_entries() -> list[dict]:
    if os.name != "nt":
        return []
    try:
        import ctypes
        from ctypes import wintypes

        TH32CS_SNAPPROCESS = 0x00000002
        INVALID_HANDLE_VALUE = ctypes.c_void_p(-1).value

        class PROCESSENTRY32W(ctypes.Structure):
            _fields_ = [
                ("dwSize", wintypes.DWORD),
                ("cntUsage", wintypes.DWORD),
                ("th32ProcessID", wintypes.DWORD),
                ("th32DefaultHeapID", ctypes.c_size_t),
                ("th32ModuleID", wintypes.DWORD),
                ("cntThreads", wintypes.DWORD),
                ("th32ParentProcessID", wintypes.DWORD),
                ("pcPriClassBase", ctypes.c_long),
                ("dwFlags", wintypes.DWORD),
                ("szExeFile", wintypes.WCHAR * 260),
            ]

        kernel32 = ctypes.windll.kernel32
        snapshot = kernel32.CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
        if snapshot == INVALID_HANDLE_VALUE:
            return []

        entries: list[dict] = []
        try:
            entry = PROCESSENTRY32W()
            entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
            has_item = bool(kernel32.Process32FirstW(snapshot, ctypes.byref(entry)))
            while has_item:
                entries.append(
                    {
                        "pid": int(entry.th32ProcessID),
                        "ppid": int(entry.th32ParentProcessID),
                        "exe": str(entry.szExeFile or ""),
                    }
                )
                has_item = bool(kernel32.Process32NextW(snapshot, ctypes.byref(entry)))
        finally:
            kernel32.CloseHandle(snapshot)
        return entries
    except Exception:
        return []


def _resolve_browser_root_pid(process_pid: int) -> Optional[int]:
    base_pid = int(process_pid or 0)
    if base_pid <= 0 or os.name != "nt":
        return base_pid or None

    entries = _windows_process_entries()
    if not entries:
        return base_pid

    by_pid = {int(item.get("pid", 0)): item for item in entries}
    root_entry = by_pid.get(base_pid)
    if root_entry and str(root_entry.get("exe", "")).lower() == "chrome.exe":
        return base_pid

    direct_children = [
        item
        for item in entries
        if int(item.get("ppid", 0)) == base_pid and str(item.get("exe", "")).lower() == "chrome.exe"
    ]
    if direct_children:
        direct_children.sort(key=lambda item: int(item.get("pid", 0)))
        return int(direct_children[0].get("pid", 0)) or base_pid

    queue = [base_pid]
    seen = {base_pid}
    while queue:
        current = queue.pop(0)
        children = [item for item in entries if int(item.get("ppid", 0)) == current]
        for child in children:
            child_pid = int(child.get("pid", 0))
            if child_pid <= 0 or child_pid in seen:
                continue
            if str(child.get("exe", "")).lower() == "chrome.exe":
                return child_pid
            seen.add(child_pid)
            queue.append(child_pid)
    return base_pid


def _playwright_browser_pid(browser) -> Optional[int]:
    try:
        impl = getattr(browser, "_impl_obj", None)
        connection = getattr(impl, "_connection", None)
        transport = getattr(connection, "_transport", None)
        proc = getattr(transport, "_proc", None)
        pid = int(getattr(proc, "pid", 0) or 0)
        if not pid:
            return None
        return _resolve_browser_root_pid(pid)
    except Exception:
        return None


def _start_passive_browser_guard(browser) -> None:
    _stop_passive_browser_guard()
    if os.name != "nt":
        return
    if bool(getattr(builtins, "stc_browser_headless", False)):
        return
    if not bool(getattr(builtins, "stc_auto_minimize_browser", True)):
        return

    browser_pid = _playwright_browser_pid(browser)
    if not browser_pid:
        logger.info("[BrowserGuard] Could not resolve Playwright browser pid; using CDP minimize only.")
        return

    guard = PassiveBrowserGuard(browser_pid)
    guard.start()
    setattr(builtins, "stc_browser_passive_guard", guard)
    logger.info("[BrowserGuard] Passive guard armed for pid=%s", browser_pid)


# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â
# SECTION 2 Ã¢â‚¬â€ UTILITIES
# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â


def _normalize(raw: str) -> str:
    """
    ChuÃ¡ÂºÂ©n hÃƒÂ³a sÃ¡Â»â€˜ kÃƒÂ½ hiÃ¡Â»â€¡u vÃ¡Â»Â dÃ¡ÂºÂ¡ng so sÃƒÂ¡nh an toÃƒÂ n.

    VÃ¡ÂºÂ¤N Ã„ÂÃ¡Â»â‚¬: STC render cÃƒÂ¹ng kÃƒÂ½ hiÃ¡Â»â€¡u theo nhiÃ¡Â»Âu format:
      Excel:  "18305/THADS-NV"
      DOM:    "18305 / THADS-NV"          Ã¢â€ Â space quanh /
      DOM:    "18305\\u00a0/\\u00a0THADS" Ã¢â€ Â non-breaking space
    Playwright :has-text() = exact substring match Ã¢â€ â€™ khÃƒÂ´ng khÃ¡Â»â€ºp.

    GIÃ¡ÂºÂ¢I PHÃƒÂP: xÃƒÂ³a mÃ¡Â»Âi whitespace + lowercase + chuÃ¡ÂºÂ©n hÃƒÂ³a dash.
    ÃƒÂp dÃ¡Â»Â¥ng cÃ¡ÂºÂ£ hai phÃƒÂ­a (normalize cÃ¡ÂºÂ£ needle lÃ¡ÂºÂ«n haystack).
    """
    if not raw:
        return ""
    s = str(raw).strip().lower()

    # Best-effort repair for mojibake text that appears as "Ã...", "Â...", etc.
    marker_score = sum(s.count(m) for m in ("Ã", "Â", "Ä", "á»", "â"))
    if marker_score > 0:
        for enc in ("latin1", "cp1252"):
            try:
                repaired = s.encode(enc, errors="strict").decode("utf-8", errors="strict")
            except Exception:
                continue
            repaired_score = sum(repaired.count(m) for m in ("Ã", "Â", "Ä", "á»", "â"))
            if repaired and repaired_score < marker_score:
                s = repaired
                marker_score = repaired_score

    # Accent-insensitive + whitespace/punctuation-insensitive
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"[\u2013\u2014\u2212\u2010\u2011]", "-", s)
    s = re.sub(r"[\s\u00a0\u200b\u200c\u200d\ufeff]+", "", s)
    s = re.sub(r"[^a-z0-9]+", "", s)
    return s


def _dedupe_preserve_strings(values: list[str]) -> list[str]:
    seen: set[str] = set()
    ordered: list[str] = []
    for value in values:
        text = str(value or "").strip()
        if not text:
            continue
        key = text.lower()
        if key in seen:
            continue
        seen.add(key)
        ordered.append(text)
    return ordered


def _toolbar_query_variants(field_label: str, raw_query: object) -> list[str]:
    query = _coerce_excel_text(raw_query).strip()
    if not query:
        return []

    variants: list[str] = [query]
    canonical_field = _normalize(field_label)

    if canonical_field == _normalize("so ky hieu"):
        normalized = unicodedata.normalize("NFKC", query)
        normalized = re.sub(r"[\u2013\u2014\u2212\u2010\u2011]", "-", normalized)
        normalized = re.sub(r"\s*/\s*", "/", normalized)
        normalized = re.sub(r"\s*-\s*", "-", normalized)
        normalized = re.sub(r"\s+", " ", normalized).strip()
        variants.append(normalized)

        ascii_variant = unicodedata.normalize("NFKD", normalized)
        ascii_variant = "".join(ch for ch in ascii_variant if not unicodedata.combining(ch))
        ascii_variant = ascii_variant.replace("đ", "d").replace("Đ", "D")
        variants.append(ascii_variant)

        if "/" in normalized:
            suffix = normalized.split("/", 1)[1].strip()
            if suffix:
                variants.append(suffix)
        if "/" in ascii_variant:
            ascii_suffix = ascii_variant.split("/", 1)[1].strip()
            if ascii_suffix:
                variants.append(ascii_suffix)

        slashless = normalized.replace("/", " ")
        slashless = re.sub(r"\s+", " ", slashless).strip()
        variants.append(slashless)

    return _dedupe_preserve_strings(variants)


def _safe_filename(raw: str, max_len: int = 120) -> str:
    """
    Sanitizer an toÃƒÂ n cho tÃƒÂªn file/thÃ†Â° mÃ¡Â»Â¥c.

    Rule:
    - bÃ¡Â»Â dÃ¡ÂºÂ¥u tiÃ¡ÂºÂ¿ng ViÃ¡Â»â€¡t Ã„â€˜Ã¡Â»Æ’ tÃƒÂªn Ã¡Â»â€¢n Ã„â€˜Ã¡Â»â€¹nh trÃƒÂªn Windows
    - giÃ¡Â»Â¯ chÃ¡Â»Â¯, sÃ¡Â»â€˜, khoÃ¡ÂºÂ£ng trÃ¡ÂºÂ¯ng, dÃ¡ÂºÂ¥u gÃ¡ÂºÂ¡ch nÃ¡Â»â€˜i, gÃ¡ÂºÂ¡ch dÃ†Â°Ã¡Â»â€ºi, dÃ¡ÂºÂ¥u chÃ¡ÂºÂ¥m
    - loÃ¡ÂºÂ¡i bÃ¡Â»Â kÃƒÂ½ tÃ¡Â»Â± cÃ¡ÂºÂ¥m cÃ¡Â»Â§a filesystem
    """
    if raw is None:
        return ""
    text = unicodedata.normalize("NFKC", str(raw)).replace("đ", "d").replace("Đ", "D")
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = re.sub(r"[<>:\"/\\|?*\x00-\x1f]", " ", text)
    text = "".join(
        ch for ch in text if ch.isalnum() or ch.isspace() or ch in {"-", "_", ".", "(", ")", ","}
    )
    text = re.sub(r"\s+", " ", text).strip()
    text = text.strip(" ._-")
    return text[:max_len]


def _short_name_piece(raw: object, max_words: int = 8, max_len: int = 80) -> str:
    """RÃƒÂºt ngÃ¡ÂºÂ¯n nÃ¡Â»â„¢i dung mÃƒÂ´ tÃ¡ÂºÂ£ Ã„â€˜Ã¡Â»Æ’ trÃƒÂ¡nh tÃƒÂªn quÃƒÂ¡ dÃƒÂ i."""
    text = _safe_filename(raw, max_len=max_len * 3)
    if not text:
        return ""
    parts = text.split()
    if len(parts) > max_words:
        text = " ".join(parts[:max_words])
    return text[:max_len].strip(" ._-")


def _safe_symbol_component(raw: object, max_len: int = 80) -> str:
    """
    GiÃ¡Â»Â¯ sÃ¡Â»â€˜ kÃƒÂ½ hiÃ¡Â»â€¡u cÃƒÂ ng gÃ¡ÂºÂ§n bÃ¡ÂºÂ£n gÃ¡Â»â€˜c cÃƒÂ ng tÃ¡Â»â€˜t nhÃ†Â°ng vÃ¡ÂºÂ«n an toÃƒÂ n cho filesystem.

    VÃƒÂ­ dÃ¡Â»Â¥: 1535/TCS4-QLDN -> 1535-TCS4-QLDN
    """
    text = unicodedata.normalize("NFKC", str(raw or "")).strip()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = re.sub(r"[\\/]+", "-", text)
    text = re.sub(r"[<>:\"|?*\x00-\x1f]", "-", text)
    text = "".join(ch for ch in text if ch.isalnum() or ch in {"-", "_", ".", " "})
    text = re.sub(r"\s+", " ", text).strip()
    text = re.sub(r"-{2,}", "-", text)
    return text[:max_len].strip(" ._-")


def _safe_download_filename(raw: str, default_ext: str = ".pdf", max_len: int = 150) -> str:
    """
    Sanitizer riÃƒÂªng cho file tÃ¡ÂºÂ£i vÃ¡Â»Â.

    KhÃƒÂ¡c vÃ¡Â»â€ºi `_safe_filename()`:
    - giÃ¡Â»Â¯ extension hÃ¡Â»Â£p lÃ¡Â»â€¡ cÃ¡Â»Â§a PDF/ZIP nÃ¡ÂºÂ¿u cÃƒÂ³
    - loÃ¡ÂºÂ¡i bÃ¡Â»Â kÃƒÂ½ tÃ¡Â»Â± Ã„â€˜Ã¡ÂºÂ·c biÃ¡Â»â€¡t khÃ¡Â»Âi phÃ¡ÂºÂ§n tÃƒÂªn
    - trÃƒÂ¡nh tÃƒÂªn file rÃ¡Â»â€”ng, tÃƒÂªn thiÃ¡ÂºÂ¿t bÃ¡Â»â€¹ Windows, dÃ¡ÂºÂ¥u chÃ¡ÂºÂ¥m / khoÃ¡ÂºÂ£ng trÃ¡ÂºÂ¯ng cuÃ¡Â»â€˜i
    """
    reserved = {
        "CON",
        "PRN",
        "AUX",
        "NUL",
        "COM1",
        "COM2",
        "COM3",
        "COM4",
        "COM5",
        "COM6",
        "COM7",
        "COM8",
        "COM9",
        "LPT1",
        "LPT2",
        "LPT3",
        "LPT4",
        "LPT5",
        "LPT6",
        "LPT7",
        "LPT8",
        "LPT9",
    }
    name = os.path.basename(str(raw or "").strip()) or f"download{default_ext}"
    stem, ext = os.path.splitext(name)
    stem = _safe_filename(stem, max_len=max_len)
    ext = re.sub(r"[^A-Za-z0-9.]", "", ext).strip()
    if not ext:
        ext = default_ext
    if ext and not ext.startswith("."):
        ext = f".{ext}"
    if not stem:
        stem = "download"
    if stem.upper() in reserved:
        stem = f"_{stem}"
    return f"{stem[:max_len]}{ext.lower()}"


def _compose_name(*parts: object, max_len: int = 120, sep: str = "_") -> str:
    """
    GhÃƒÂ©p tÃƒÂªn file/thÃ†Â° mÃ¡Â»Â¥c tÃ¡Â»Â« nhiÃ¡Â»Âu thÃƒÂ nh phÃ¡ÂºÂ§n an toÃƒÂ n.

    MÃ¡Â»Â¥c tiÃƒÂªu:
    - GiÃ¡Â»Â¯ `SÃ¡Â»â€˜ Ã„â€˜Ã¡ÂºÂ¿n` hiÃ¡Â»Æ’n thÃ¡Â»â€¹ rÃƒÂµ rÃƒÂ ng trong tÃƒÂªn thÃ†Â° mÃ¡Â»Â¥c con vÃƒÂ  tÃƒÂªn file.
    - BÃ¡Â»Â phÃ¡ÂºÂ§n rÃ¡Â»â€”ng, chuÃ¡ÂºÂ©n hÃƒÂ³a khoÃ¡ÂºÂ£ng trÃ¡ÂºÂ¯ng vÃƒÂ  kÃƒÂ½ tÃ¡Â»Â± hÃ¡Â»â€¡ thÃ¡Â»â€˜ng.
    - TrÃ¡ÂºÂ£ vÃ¡Â»Â tÃƒÂªn Ã¡Â»â€¢n Ã„â€˜Ã¡Â»â€¹nh Ã„â€˜Ã¡Â»Æ’ dÃƒÂ¹ng lÃ¡ÂºÂ¡i khi resume / dedupe.
    """
    cleaned: list[str] = []
    for part in parts:
        text = str(part or "").strip()
        if not text:
            continue
        text = re.sub(r"\s+", " ", text)
        text = _safe_filename(text, max_len=max_len)
        text = text.strip(" ._-")
        if text:
            cleaned.append(text)
    if not cleaned:
        return "document"
    joined = sep.join(cleaned)
    joined = re.sub(rf"{re.escape(sep)}+", sep, joined)
    joined = joined.strip(" ._-")
    return joined[:max_len] if joined else "document"


def _record_day_month(record_id: object) -> str:
    """
    LÃ¡ÂºÂ¥y `dd.mm` tÃ¡Â»Â« Record_ID hiÃ¡Â»â€¡n tÃ¡ÂºÂ¡i.

    Record_ID Ã„â€˜ang cÃƒÂ³ dÃ¡ÂºÂ¡ng `yy.m.d.VBDEN`, nÃƒÂªn cÃ¡ÂºÂ§n Ã„â€˜Ã¡ÂºÂ£o sang `dd.mm`.
    NÃ¡ÂºÂ¿u khÃƒÂ´ng parse Ã„â€˜Ã†Â°Ã¡Â»Â£c thÃƒÂ¬ fallback sang ngÃƒÂ y hiÃ¡Â»â€¡n tÃ¡ÂºÂ¡i.
    """
    text = str(record_id or "").strip()
    m = re.match(r"^\d{2}\.(\d{1,2})\.(\d{1,2})", text)
    if m:
        month = int(m.group(1))
        day = int(m.group(2))
        return f"{day:02d}.{month:02d}"
    return datetime.now().strftime("%d.%m")


def _row_day_month(row: dict, record_id: object = "") -> str:
    row = row or {}
    for key in (
        "ngay_den_col",
        "ngay_den",
        "Ngày đến",
        "ngày đến",
        "Ngay den",
        "ngay den",
    ):
        parsed = _parse_date_value(row.get(key), default_today=False)
        if parsed:
            return parsed.strftime("%d.%m")
    return _record_day_month(record_id or row.get("Record_ID", ""))


def _resolved_download_agency_name(raw_agency: object, symbol: object = "") -> str:
    raw_text = str(raw_agency or "").strip()
    resolved = str(shared_resolve_agency_name(raw_text, symbol) or "").strip()
    if resolved:
        return resolved
    symbol_text = str(shared_canonical_agency_from_symbol(symbol) or "").strip()
    if symbol_text:
        return symbol_text
    return raw_text


def _row_raw_agency_name(row: dict) -> str:
    return str(
        row.get("don_vi_ban_hanh_col")
        or row.get("don_vi_ban_hanh")
        or row.get("C? quan ban h?nh")
        or row.get("c? quan ban h?nh")
        or ""
    ).strip()


def _row_resolved_download_agency_name(row: dict) -> str:
    symbol = row.get("so_ky_hieu_col", "") or row.get("so_ky_hieu", "")
    return _resolved_download_agency_name(_row_raw_agency_name(row), symbol)


def _build_document_name_parts(row: dict, symbol: object) -> tuple[str, str]:
    """
    T?ch ri?ng t?n th? m?c v? t?n file ?? tr?nh nh?n ??i path.

    Logic ??t t?n ???c ??c t? `runtime_rules.jsonc` ?? ng??i d?ng c? th? ??i nhanh
    m? kh?ng ph?i s?a core logic.
    """
    naming_rules = _load_runtime_rules().get("download_naming", {})
    title_max_words = max(1, _safe_int(naming_rules.get("trimmed_title_max_words"), 5))
    title_max_len = max(8, _safe_int(naming_rules.get("trimmed_title_max_len"), 35))
    file_title_max_words = max(1, _safe_int(naming_rules.get("file_title_max_words"), 16))
    file_title_max_len = max(8, _safe_int(naming_rules.get("file_title_max_len"), 140))
    symbol_max_len = max(8, _safe_int(naming_rules.get("symbol_max_len"), 80))
    so_den_max_len = max(4, _safe_int(naming_rules.get("so_den_max_len"), 12))
    agency_max_len = max(20, _safe_int(naming_rules.get("agency_file_max_len"), 100))
    folder_max_len = max(12, _safe_int(naming_rules.get("folder_max_len"), 70))
    file_max_len = max(8, _safe_int(naming_rules.get("file_max_len"), 220))

    tokens = _build_runtime_rule_tokens(
        row=row,
        symbol=symbol,
        title_max_words=title_max_words,
        title_max_len=title_max_len,
        file_title_max_words=file_title_max_words,
        file_title_max_len=file_title_max_len,
        symbol_max_len=symbol_max_len,
        so_den_max_len=so_den_max_len,
        agency_max_len=agency_max_len,
    )

    folder_fallback = _compose_name(
        tokens.get("Symbol", ""),
        tokens.get("SoDen", ""),
        tokens.get("DayMonth", ""),
        max_len=folder_max_len,
    )
    file_fallback = _compose_name(
        tokens.get("Symbol", ""),
        tokens.get("FileTitle", ""),
        max_len=file_max_len,
    )

    folder_base = _render_runtime_name_template(
        naming_rules.get("folder_template"),
        tokens,
        max_len=folder_max_len,
        fallback=folder_fallback or "document",
    )
    file_base = _render_runtime_name_template(
        naming_rules.get("file_template"),
        tokens,
        max_len=file_max_len,
        fallback=file_fallback or "document",
    )
    return folder_base, file_base


def _download_agency_folder_name(agency: object, symbol: object = "", max_len: int = 24) -> str:
    naming_rules = _load_runtime_rules().get("download_naming", {})
    configured_max_len = max(8, _safe_int(naming_rules.get("agency_folder_max_len"), max_len))
    agency_text = _resolved_download_agency_name(agency, symbol)
    agency_text = agency_text or "Can xac minh co quan ban hanh"
    return _safe_filename(agency_text, max_len=configured_max_len) or "Can xac minh co quan ban hanh"


def _manifest_agency_name(row: dict) -> str:
    return _row_resolved_download_agency_name(row)


def _build_compact_document_name_parts(row: dict, symbol: object) -> tuple[str, str]:
    naming_rules = _load_runtime_rules().get("download_naming", {})
    compact_symbol_max_len = max(8, _safe_int(naming_rules.get("compact_symbol_max_len"), 26))
    compact_folder_max_len = max(12, _safe_int(naming_rules.get("compact_folder_max_len"), 36))
    compact_file_max_len = max(8, _safe_int(naming_rules.get("compact_file_max_len"), 24))
    so_den = _safe_filename(row.get("so_den", ""), max_len=12)
    symbol_piece = _safe_symbol_component(symbol, max_len=compact_symbol_max_len) or _safe_filename(
        symbol, max_len=compact_symbol_max_len
    )
    day_month = _row_day_month(row, row.get("Record_ID", ""))
    folder_name = _compose_name(symbol_piece, so_den, day_month, max_len=compact_folder_max_len)
    file_base = _compose_name(symbol_piece, so_den, day_month, max_len=compact_file_max_len)
    return folder_name or "document", file_base or "document"


def _resolve_task_path(raw: object, base_dir: str, default_path: str) -> str:
    text = os.path.expanduser(os.path.expandvars(str(raw or "").strip()))
    if text:
        if os.path.isabs(text):
            return text
        return os.path.abspath(os.path.join(base_dir, text))
    return os.path.abspath(default_path)


def _is_legacy_placeholder_path(raw: object, placeholders: set[str]) -> bool:
    text = str(raw or "").strip().replace("\\", "/").lower()
    if not text:
        return True
    normalized = {item.replace("\\", "/").lower() for item in placeholders}
    return text in normalized


def _sanitize_excel_hyperlink_formula(value: object) -> str:
    """
    Keep only safe HYPERLINK formulas for Excel export.
    Broken formulas like '=HYPERLINK("D:\\OPENCO...' can corrupt workbook XML
    and trigger Excel recovery ("Removed Records: Formula").
    """
    raw = str(value or "").strip()
    if not raw:
        return ""

    if "HYPERLINK(" not in raw.upper():
        return raw

    if not raw.lstrip().startswith("="):
        return raw

    valid = re.match(
        r'^\s*=HYPERLINK\(\s*"([^"]+)"\s*,\s*"([^"]*)"\s*\)\s*$',
        raw,
        flags=re.IGNORECASE,
    )
    if valid:
        path = valid.group(1).replace('"', '""')
        label = (valid.group(2) or "M? File").replace('"', '""')
        return f'=HYPERLINK("{path}", "{label}")'

    salvage = re.match(r'^\s*=HYPERLINK\(\s*"([^"]+)', raw, flags=re.IGNORECASE)
    if salvage:
        path = salvage.group(1).strip()
        if path and "..." not in path:
            path = path.replace('"', '""')
            return f'=HYPERLINK("{path}", "M? File")'

    logger.warning("[ExcelGuard] Dropped malformed hyperlink formula: %r", raw[:160])
    return ""


def _sync_excel_row_fields(row: dict) -> dict:
    """
    Ã„ÂÃ¡Â»â€œng bÃ¡Â»â„¢ key nÃ¡Â»â„¢i bÃ¡Â»â„¢ vÃƒÂ  key Excel Ã„â€˜Ã¡Â»Æ’ export khÃƒÂ´ng bÃ¡Â»â€¹ rÃ†Â¡i cÃ¡Â»â„¢t.

    Ã†Â¯u tiÃƒÂªn key snake_case cho logic bot, Ã„â€˜Ã¡Â»â€œng thÃ¡Â»Âi ghi song song key tiÃ¡ÂºÂ¿ng ViÃ¡Â»â€¡t
    Ã„â€˜Ã¡Â»Æ’ lÃ¡Â»â€ºp export luÃƒÂ´n cÃƒÂ³ dÃ¡Â»Â¯ liÃ¡Â»â€¡u Ã„â€˜ÃƒÂºng cÃ¡Â»â„¢t.
    """
    so_den_value = str(row.get("so_den", row.get("SÃ¡Â»â€˜ Ã„â€˜Ã¡ÂºÂ¿n", "")))
    symbol_value = str(row.get("so_ky_hieu_col", row.get("SÃ¡Â»â€˜ kÃƒÂ½ hiÃ¡Â»â€¡u", "")))
    # Keep both legacy mojibake keys and the current export headers populated.
    row["SÃ¡Â»â€˜ Ã„â€˜Ã¡ÂºÂ¿n"] = so_den_value
    row["Sá»‘ Ä‘áº¿n"] = so_den_value
    row["SÃ¡Â»â€˜ kÃƒÂ½ hiÃ¡Â»â€¡u"] = symbol_value
    row["Sá»‘ kÃ½ hiá»‡u"] = symbol_value
    row["kÃ½ hiá»‡u"] = symbol_value
    row["ký hiệu"] = symbol_value
    inferred_form = infer_document_form_from_record(row)
    if inferred_form:
        row["hinh_thuc_col"] = inferred_form
    form_value = str(row.get("hinh_thuc_col", row.get("HÃ¬nh thá»©c", "")))
    ngay_van_ban_value = str(row.get("ngay_van_ban_col", row.get("NgÃƒÂ y ban hÃƒÂ nh", "")))
    ngay_den_value = str(row.get("ngay_den_col", row.get("NgÃƒÂ y Ã„â€˜Ã¡ÂºÂ¿n", "")))
    agency_value = str(row.get("don_vi_ban_hanh_col", row.get("CÃ†Â¡ quan ban hÃƒÂ nh", "")))
    title_value = str(row.get("trich_yeu_col", row.get("TrÃƒÂ­ch yÃ¡ÂºÂ¿u", "")))
    deadline_value = str(row.get("han_xu_ly_col", row.get("HÃ¡ÂºÂ¡n xÃ¡Â»Â­ lÃƒÂ½", "")))
    row["HÃ¬nh thá»©c"] = form_value
    row["Hình thức"] = form_value
    row["NgÃƒÂ y ban hÃƒÂ nh"] = ngay_van_ban_value
    row["ngày ban hành"] = ngay_van_ban_value
    row["Ngày ban hành"] = ngay_van_ban_value
    row["NgÃƒÂ y Ã„â€˜Ã¡ÂºÂ¿n"] = ngay_den_value
    row["ngÃ y Ä‘áº¿n"] = ngay_den_value
    row["ngày đến"] = ngay_den_value
    row["Ngày đến"] = ngay_den_value
    row["CÃ†Â¡ quan ban hÃƒÂ nh"] = agency_value
    row["cÆ¡ quan ban hÃ nh"] = agency_value
    row["cơ quan ban hành"] = agency_value
    row["Cơ quan ban hành"] = agency_value
    row["TrÃƒÂ­ch yÃ¡ÂºÂ¿u"] = title_value
    row["trÃ­ch yáº¿u"] = title_value
    row["trích yếu"] = title_value
    row["Trích yếu"] = title_value
    row["HÃ¡ÂºÂ¡n xÃ¡Â»Â­ lÃƒÂ½"] = deadline_value
    row["háº¡n xá»­ lÃ½"] = deadline_value
    row["hạn xử lý"] = deadline_value
    row["Hạn xử lý"] = deadline_value
    row["deadline_days_display"] = str(
        row.get("deadline_days_display", row.get("Sá»‘ ngÃ y xá»­ lÃ½", ""))
    )
    row["Sá»‘ ngÃ y xá»­ lÃ½"] = row["deadline_days_display"]
    row["LÃ„Â©nh vÃ¡Â»Â±c"] = str(row.get("linh_vuc_col", row.get("LÃ„Â©nh vÃ¡Â»Â±c", "")))
    row["ChÃ¡Â»Ân tÃ¡ÂºÂ£i file (x)"] = str(
        row.get("chon_tai_file", row.get("ChÃ¡Â»Ân tÃ¡ÂºÂ£i file (x)", ""))
    )
    end_reason_value = str(
        row.get("ly_do_ket_thuc_vb_col", row.get("LÃƒÂ½ do kÃ¡ÂºÂ¿t thÃƒÂºc vÃ„Æ’n bÃ¡ÂºÂ£n", ""))
    )
    tra_lai_vb_value = str(
        row.get("tra_lai_vb_col", row.get("Trả lại VB", row.get("Tra lai VB", "")))
    )
    chuyen_xu_ly_value = str(
        row.get(
            "chuyen_xu_ly_col",
            row.get(
                "chuyen_van_ban_col",
                row.get(
                    "Chuyển xử lý",
                    row.get("Chuyển văn bản", row.get("Chuyen xu ly", "")),
                ),
            ),
        )
    )
    van_ban_tra_loi_value = str(
        row.get(
            "van_ban_tra_loi_col",
            row.get("Văn bản trả lời", row.get("Van ban tra loi", "")),
        )
    )
    row["LÃƒÂ½ do kÃ¡ÂºÂ¿t thÃƒÂºc vÃ„Æ’n bÃ¡ÂºÂ£n"] = end_reason_value
    row["lÃ½ do káº¿t thÃºc vÄƒn báº£n"] = end_reason_value
    row["Trả lại VB"] = tra_lai_vb_value
    row["Chuyển xử lý"] = chuyen_xu_ly_value
    row["Chuyển văn bản"] = chuyen_xu_ly_value
    row["Văn bản trả lời"] = van_ban_tra_loi_value
    row["NgÃ†Â°Ã¡Â»Âi thÃ¡Â»Â±c hiÃ¡Â»â€¡n"] = str(
        row.get("nguoi_thuc_hien", row.get("NgÃ†Â°Ã¡Â»Âi thÃ¡Â»Â±c hiÃ¡Â»â€¡n", ""))
    )
    row["Tracelog"] = str(row.get("tracelog", row.get("Tracelog", "")))
    download_value = _sanitize_excel_hyperlink_formula(
        row.get("download_path", row.get("file download", ""))
    )
    row["download_path"] = download_value
    row["file download"] = download_value
    row["Bot_Metadata"] = str(row.get("Bot_Metadata", ""))
    row["??????????????ng d??????n file l????u"] = download_value
    delete_value = _row_delete_data_value(row)
    row["delete_data"] = delete_value
    row["Xoá dữ liệu"] = delete_value
    row["XoÃ¡ dá»¯ liá»‡u"] = delete_value
    return row


def _coerce_excel_text(value) -> str:
    """Return a stable text value for Excel-loaded cells."""
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass
    return lean_raw_value(value)


_DELETE_DATA_HEADER_ALIASES = (
    "Xoá dữ liệu",
    "Xóa dữ liệu",
    "XoÃ¡ dá»¯ liá»‡u",
    "XÃ³a dá»¯ liá»‡u",
    "delete_data",
    "xoa_du_lieu",
)


def _row_delete_data_value(row: Optional[dict]) -> str:
    raw_value = _excel_series_text({} if row is None else row, *_DELETE_DATA_HEADER_ALIASES)
    folded = unicodedata.normalize("NFKD", _coerce_excel_text(raw_value))
    folded = "".join(ch for ch in folded if not unicodedata.combining(ch)).strip().lower()
    if folded in {"co", "xoa", "x", "1", "true", "yes", "y"}:
        return "XOA"
    return normalize_checkbox_display(raw_value)

def _clean_cell_text(value: object, default: str = "") -> str:
    """Normalize optional portal text fields before writing back to row payloads."""
    text = lean_raw_value(value)
    if not text:
        return default
    text = re.sub(r"\s+", " ", text).strip()
    return text or default


_DATE_SCOPE_FALLBACK_OPTIONS = (3, 5, 7, 15, 30)


def _date_scope_key(raw_value: object) -> str:
    text = "" if raw_value is None else str(raw_value)
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.replace("đ", "d").replace("Đ", "D")
    return re.sub(r"[^a-z0-9]+", "", text.lower())


def _cli_arg_value(*names: str) -> Optional[str]:
    normalized_names = {str(name).strip() for name in names if str(name).strip()}
    argv = list(sys.argv[1:])
    for idx, arg in enumerate(argv):
        if not isinstance(arg, str):
            continue
        for name in normalized_names:
            if arg == name and idx + 1 < len(argv):
                return str(argv[idx + 1])
            if arg.startswith(f"{name}="):
                return arg.split("=", 1)[1]
    return None


def _parse_date_value(raw_value: object, *, default_today: bool = False):
    if isinstance(raw_value, datetime):
        return raw_value.date()
    try:
        if hasattr(raw_value, "to_pydatetime"):
            return raw_value.to_pydatetime().date()
    except Exception:
        pass

    text = _coerce_excel_text(raw_value).strip()
    if not text:
        return datetime.now().date() if default_today else None
    if text.lower() in {"today", "now", "hom nay"}:
        return datetime.now().date()

    compact = text.strip()
    if re.fullmatch(r"\d{5}(?:\.\d+)?", compact):
        try:
            return (datetime(1899, 12, 30) + timedelta(days=int(float(compact)))).date()
        except Exception:
            pass

    normalized = re.sub(r"\s+", " ", compact)
    normalized = re.sub(r"(\d{1,2})h\d{1,2}", "", normalized, flags=re.IGNORECASE).strip()
    match = re.search(r"(\d{4})[./-](\d{1,2})[./-](\d{1,2})", normalized)
    if match:
        try:
            return datetime(
                int(match.group(1)),
                int(match.group(2)),
                int(match.group(3)),
            ).date()
        except Exception:
            pass

    match = re.search(r"(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})", normalized)
    if match:
        try:
            year = int(match.group(3))
            if year < 100:
                year += 2000
            return datetime(year, int(match.group(2)), int(match.group(1))).date()
        except Exception:
            pass

    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y-%m-%d", "%Y/%m/%d"):
        try:
            return datetime.strptime(normalized[:10], fmt).date()
        except Exception:
            continue

    try:
        parsed = pd.to_datetime(normalized, dayfirst=True, errors="coerce")
        if not pd.isna(parsed):
            return parsed.date()
    except Exception:
        pass
    return datetime.now().date() if default_today else None


def _date_scope_allowed_days() -> list[int]:
    rules = _load_runtime_rules().get("date_scope", {})
    raw_options = rules.get("allowed_window_days", _DATE_SCOPE_FALLBACK_OPTIONS)
    if not isinstance(raw_options, (list, tuple, set)):
        raw_options = _DATE_SCOPE_FALLBACK_OPTIONS
    days = sorted({_safe_int(item, 0) for item in raw_options if _safe_int(item, 0) > 0})
    return days or list(_DATE_SCOPE_FALLBACK_OPTIONS)


def _build_date_scope(
    days_value: object = 0, anchor_value: object = None, *, source: str = "runtime"
) -> dict:
    days = _safe_int(days_value, 0)
    anchor_date = _parse_date_value(anchor_value, default_today=True)
    if days <= 0:
        return {
            "enabled": False,
            "mode": "all",
            "days": 0,
            "anchor_date": anchor_date.isoformat(),
            "start_date": "",
            "end_date": "",
            "source": source,
            "label": "ALL",
        }
    start_date = anchor_date - timedelta(days=max(0, days - 1))
    return {
        "enabled": True,
        "mode": "window",
        "days": days,
        "anchor_date": anchor_date.isoformat(),
        "start_date": start_date.isoformat(),
        "end_date": anchor_date.isoformat(),
        "source": source,
        "label": f"{days} days | {start_date.isoformat()}..{anchor_date.isoformat()}",
    }


def _date_scope_enabled(scope: Optional[dict]) -> bool:
    return isinstance(scope, dict) and _safe_bool(scope.get("enabled"), False)


def _date_scope_summary(scope: Optional[dict]) -> str:
    if not _date_scope_enabled(scope):
        anchor = scope.get("anchor_date", "") if isinstance(scope, dict) else ""
        return f"ALL | scrape/download all rows | anchor={anchor or 'today'}"
    return (
        f"{scope.get('days')} days | Ngay den "
        f"{scope.get('start_date')}..{scope.get('end_date')} | anchor={scope.get('anchor_date')}"
    )


def _date_scope_override_from_cli_or_env() -> Optional[dict]:
    days_raw = (
        _cli_arg_value("--date-scope-days", "--date-scope")
        or os.environ.get("STC_DATE_SCOPE_DAYS")
        or os.environ.get("STC_DATE_SCOPE")
    )
    anchor_raw = (
        _cli_arg_value("--date-anchor", "--date-anchor-date")
        or os.environ.get("STC_DATE_ANCHOR_DATE")
        or os.environ.get("STC_DATE_ANCHOR")
    )
    if days_raw is None and anchor_raw is None:
        return None
    days_text = str(days_raw or "").strip().lower()
    days_value = 0 if days_text in {"", "0", "all", "full", "het"} else days_text
    if days_raw is None:
        days_value = _load_runtime_rules().get("date_scope", {}).get("default_window_days", 0)
    return _build_date_scope(days_value, anchor_raw or "today", source="cli_or_env")


def _normalize_mode_selection(raw_value: object, default: str = "1") -> str:
    token = _date_scope_key(raw_value)
    aliases = {
        "1": "1",
        "mode1": "1",
        "continue": "1",
        "append": "1",
        "ghitiep": "1",
        "ghitiepdulieu": "1",
        "2": "2",
        "mode2": "2",
        "resume": "2",
        "resumecheckpoint": "2",
        "resumemode": "2",
        "checkpointresume": "2",
        "recover": "2",
        "tieptucdiemdung": "2",
        "resumedownload": "2",
        "3": "3",
        "mode3": "3",
        "new": "3",
        "newfile": "3",
        "taofile": "3",
        "taofilemoi": "3",
        "4": "4",
        "mode4": "4",
        "rewrite": "4",
        "reset": "4",
        "fromscratch": "4",
        "ghilai": "4",
        "ghilaitudau": "4",
        "5": "5",
        "mode5": "5",
        "date": "5",
        "daterange": "5",
        "xuattheongay": "5",
        "all": "all",
        "tatca": "all",
        "allmodes": "all",
    }
    default_key = aliases.get(_date_scope_key(default), "1")
    return aliases.get(token, default_key)


def _resolve_mode_bundle(selection_key: str) -> dict:
    alias_map = {
        "1": "1",
        "mode1": "1",
        "continue": "1",
        "append": "1",
        "ghitiep": "1",
        "ghitiepdulieu": "1",
        "2": "2",
        "mode2": "2",
        "resume": "2",
        "resumecheckpoint": "2",
        "resumemode": "2",
        "checkpointresume": "2",
        "recover": "2",
        "tieptucdiemdung": "2",
        "resumedownload": "2",
        "3": "3",
        "mode3": "3",
        "new": "3",
        "newfile": "3",
        "taofile": "3",
        "taofilemoi": "3",
        "4": "4",
        "mode4": "4",
        "rewrite": "4",
        "reset": "4",
        "fromscratch": "4",
        "ghilai": "4",
        "ghilaitudau": "4",
        "5": "5",
        "mode5": "5",
        "date": "5",
        "daterange": "5",
        "xuattheongay": "5",
        "all": "all",
        "tatca": "all",
        "allmodes": "all",
    }
    raw_tokens: list[str] = []
    if isinstance(selection_key, (list, tuple, set)):
        raw_tokens = [str(item) for item in selection_key]
    else:
        raw_text = str(selection_key or "").strip()
        if raw_text:
            raw_tokens = re.split(r"[\s,;+|/]+", raw_text)
    normalized_tokens: list[str] = []
    for token in raw_tokens:
        canonical = alias_map.get(_date_scope_key(token))
        if canonical:
            normalized_tokens.append(canonical)
    if not normalized_tokens:
        normalized_tokens = ["1"]

    if "all" in normalized_tokens:
        ui_selected_modes = [1, 2, 3, 4, 5]
        selected_modes = [1, 3, 4, 5]
        resume_enabled = True
    else:
        ui_selected_modes: list[int] = []
        seen_ui_modes: set[int] = set()
        for token in normalized_tokens:
            if token not in {"1", "2", "3", "4", "5"}:
                continue
            mode_id = int(token)
            if mode_id in seen_ui_modes:
                continue
            seen_ui_modes.add(mode_id)
        ui_selected_modes = [mode_id for mode_id in (1, 2, 3, 4, 5) if mode_id in seen_ui_modes]
        resume_enabled = 2 in seen_ui_modes
        selected_set = {int(token) for token in normalized_tokens if token in {"1", "3", "4", "5"}}
        if 5 in selected_set and not ({1, 3, 4} & selected_set):
            selected_set.add(1)
        if not selected_set:
            selected_set = {1}
        selected_modes = [mode_id for mode_id in (1, 3, 4, 5) if mode_id in selected_set]
        if not ui_selected_modes:
            ui_selected_modes = [1]

    if 1 in selected_modes:
        primary_mode = 1
    elif 3 in selected_modes:
        primary_mode = 3
    elif 4 in selected_modes:
        primary_mode = 4
    else:
        primary_mode = 1

    primary_scrape_mode = {1: "continue", 3: "new_file", 4: "rewrite"}[primary_mode]
    return {
        "selection": ",".join(str(x) for x in ui_selected_modes) if ui_selected_modes else "1",
        "selected_modes": selected_modes,
        "ui_selected_modes": ui_selected_modes,
        "primary_mode": primary_mode,
        "primary_scrape_mode": primary_scrape_mode,
        "mode5_enabled": 5 in selected_modes,
        "core_modes": [m for m in selected_modes if m in {1, 3, 4}],
        "resume_enabled": resume_enabled,
    }


def _mode_bundle_label(bundle: dict) -> str:
    labels = {
        1: "mode1=ghi tiep moi",
        2: "mode2=resume download",
        3: "mode3=tao file moi",
        4: "mode4=ghi lai tu dau",
        5: "mode5=xuat theo ngay den",
    }
    selected = bundle.get("ui_selected_modes", []) if isinstance(bundle, dict) else []
    if not selected and isinstance(bundle, dict):
        selected = list(bundle.get("selected_modes", []))
        if bundle.get("resume_enabled"):
            selected.append(2)
    selected = [mode_id for mode_id in (1, 2, 3, 4, 5) if int(mode_id) in {int(x) for x in selected}]
    parts = [labels.get(int(mode_id), str(mode_id)) for mode_id in selected]
    return " + ".join(parts) if parts else labels[1]


def _resume_bundle_from_checkpoint_state(state: dict, fallback_bundle: dict) -> dict:
    if not isinstance(state, dict):
        return dict(fallback_bundle or {})
    selected_modes = [int(x) for x in (state.get("selected_modes") or []) if str(x).isdigit()]
    if not selected_modes:
        scrape_mode = str(state.get("scrape_export_mode", "") or "").strip().lower()
        if scrape_mode == "new_file":
            selected_modes = [3]
        elif scrape_mode == "rewrite":
            selected_modes = [4]
        else:
            selected_modes = [1]
    return _resolve_mode_bundle(list(selected_modes) + [2])


def _checkpoint_resume_plan(state: dict) -> dict:
    if not isinstance(state, dict):
        return {"enabled": False, "reason": "checkpoint_missing"}
    stage_raw = str(state.get("last_stage", "") or "").strip()
    stage_key = _normalize(stage_raw)
    last_page = _safe_int(state.get("last_scraped_page", 0), 0)
    download_cursor = _safe_int(state.get("download_cursor", 0), 0)
    download_total = _safe_int(state.get("download_total", 0), 0)
    current_record_id = str(state.get("current_record_id", "") or "").strip()
    current_signature = str(state.get("current_signature", "") or "").strip()
    if download_cursor > 0 or download_total > 0 or current_record_id or current_signature:
        resume_backtrack = 3
        return {
            "enabled": True,
            "phase": "download",
            "download_cursor": max(1, download_cursor),
            "download_total": max(download_total, download_cursor),
            "download_backtrack": resume_backtrack,
            "download_resume_start": max(1, max(download_cursor, 1) - resume_backtrack),
            "record_id": current_record_id,
            "signature": current_signature,
            "reason": f"resume from download checkpoint stage={stage_raw or 'unknown'}",
        }
    if last_page > 0 and stage_key in {
        "scraping",
        "exporting",
        "login",
        "menuload",
        "browserclosed",
        "fatalerror",
        "stoprequested",
    }:
        backtrack_pages = 1
        return {
            "enabled": True,
            "phase": "scrape",
            "last_scraped_page": last_page,
            "scrape_backtrack_pages": backtrack_pages,
            "scrape_start_page": max(1, last_page - backtrack_pages),
            "reason": f"resume from scrape checkpoint stage={stage_raw or 'unknown'}",
        }
    return {
        "enabled": False,
        "reason": f"checkpoint stage not resumable: {stage_raw or 'empty'}",
    }


def _mode_bundle_override_from_cli_or_env() -> Optional[dict]:
    raw_mode = (
        _cli_arg_value("--mode", "--modes", "--scrape-mode", "--scrape-export-mode", "--run-mode", "--excel-mode")
        or os.environ.get("STC_MODE")
        or os.environ.get("STC_MODES")
        or os.environ.get("STC_SCRAPE_MODE")
        or os.environ.get("STC_SCRAPE_EXPORT_MODE")
        or os.environ.get("STC_RUN_MODE")
        or os.environ.get("STC_EXCEL_MODE")
    )
    if raw_mode is None:
        return None
    return _resolve_mode_bundle(raw_mode)


def _ask_mode_bundle_selection() -> dict:
    override_bundle = _mode_bundle_override_from_cli_or_env()
    if override_bundle is not None:
        return override_bundle

    default_keys = ["1"]
    if _popup_mode() == "log_only":
        return _resolve_mode_bundle(default_keys)

    options = [
        (
            "1",
            "Mode 1: Ghi tiep moi",
            "Append du lieu moi vao file mode1 moi nhat. Day la mode mac dinh.",
        ),
        (
            "2",
            "Mode 2: Resume download",
            "Noi tiep task dang do theo checkpoint scrape/download truoc do. Day la co resume, khong phai mode xuat Excel.",
        ),
        (
            "3",
            "Mode 3: Tao file moi",
            "Giu file cu va tao file mode3 moi.",
        ),
        (
            "4",
            "Mode 4: Ghi lai tu dau",
            "Xoa toan bo file Excel cu trong output roi tao lai tu dau (mode4).",
        ),
        (
            "5",
            "Mode 5: Xuat theo ngay den",
            "Sinh them file mode5 theo khoang ngay den (from/to).",
        ),
    ]
    choices = _ask_scrollable_multi_choice(
        title="Che do scrape/export",
        prompt="Tick mot, nhieu, hoac tat ca mode. Sau 10s se chay voi lua chon hien tai.",
        options=options,
        default_choices=default_keys,
        timeout_s=10,
        window_size="760x500",
    )
    return _resolve_mode_bundle(choices)


def _ask_date_scope_selection() -> dict:
    override = _date_scope_override_from_cli_or_env()
    if override is not None:
        return override

    rules = _load_runtime_rules().get("date_scope", {})
    anchor_date = _parse_date_value(rules.get("anchor_date", "today"), default_today=True)
    allowed_days = _date_scope_allowed_days()
    default_days = _safe_int(rules.get("default_window_days", 0), 0)
    default_choice = str(default_days) if default_days in allowed_days else "0"
    options = [
        (
            "0",
            "Mac dinh: quet het, download het",
            f"Khong loc cot Ngay den. Anchor template hien tai: {anchor_date.isoformat()}",
        )
    ]
    for days in allowed_days:
        start_date = anchor_date - timedelta(days=max(0, days - 1))
        options.append(
            (
                str(days),
                f"Moi nhat {days} ngay",
                f"Lay Ngay den tu {start_date.isoformat()} den {anchor_date.isoformat()}",
            )
        )

    choice = _ask_scrollable_choice(
        title="Pham vi thoi gian",
        prompt="Chon pham vi Ngay den cho scrape va download:",
        options=options,
        default_choice=default_choice,
        timeout_s=15,
        window_size="560x420",
    )
    return _build_date_scope(choice, anchor_date.isoformat(), source="portal_prompt")


def _build_mode5_date_scope(start_raw: object, end_raw: object, *, source: str = "mode5") -> dict:
    start_date = _parse_date_value(start_raw, default_today=False)
    end_date = _parse_date_value(end_raw, default_today=False)
    if start_date is None and end_date is None:
        return {
            "enabled": False,
            "mode": "mode5_range",
            "days": 0,
            "anchor_date": "",
            "start_date": "",
            "end_date": "",
            "source": source,
            "label": "",
        }
    if start_date is None:
        start_date = end_date
    if end_date is None:
        end_date = start_date
    if start_date and end_date and end_date < start_date:
        start_date, end_date = end_date, start_date
    return {
        "enabled": True,
        "mode": "mode5_range",
        "days": 0,
        "anchor_date": end_date.isoformat() if end_date else "",
        "start_date": start_date.isoformat() if start_date else "",
        "end_date": end_date.isoformat() if end_date else "",
        "source": source,
        "label": f"mode5 {start_date.isoformat()}..{end_date.isoformat()}",
    }


def _mode5_scope_override_from_cli_or_env() -> Optional[dict]:
    start_raw = (
        _cli_arg_value("--mode5-from", "--mode5-start", "--mode4-from", "--mode4-start", "--from-date")
        or os.environ.get("STC_MODE5_FROM_DATE")
        or os.environ.get("STC_MODE5_START_DATE")
        or os.environ.get("STC_MODE4_FROM_DATE")
        or os.environ.get("STC_MODE4_START_DATE")
    )
    end_raw = (
        _cli_arg_value("--mode5-to", "--mode5-end", "--mode4-to", "--mode4-end", "--to-date")
        or os.environ.get("STC_MODE5_TO_DATE")
        or os.environ.get("STC_MODE5_END_DATE")
        or os.environ.get("STC_MODE4_TO_DATE")
        or os.environ.get("STC_MODE4_END_DATE")
    )
    if start_raw is None and end_raw is None:
        return None
    scope = _build_mode5_date_scope(start_raw, end_raw, source="mode5_cli_or_env")
    return scope if _safe_bool(scope.get("enabled"), False) else None


def _ask_mode5_date_scope_selection() -> dict:
    override = _mode5_scope_override_from_cli_or_env()
    if override is not None:
        return override

    today = datetime.now().date()
    default_start = today.strftime("%d/%m/%Y")
    default_end = today.strftime("%d/%m/%Y")
    effective_timeout = _popup_auto_timeout_seconds()

    if _popup_mode() == "log_only":
        return _build_mode5_date_scope(default_start, default_end, source="mode5_auto_default")

    import tkinter as tk

    result = {"start": default_start, "end": default_end, "ok": False}
    try:
        root = tk.Tk()
    except Exception:
        return _build_mode5_date_scope(default_start, default_end, source="mode5_fallback")
    try:
        root.withdraw()
    except Exception:
        pass

    font_family = _apply_tk_window_defaults(root)
    root.title("Mode 5 - Xuat theo ngay den")
    root.geometry("520x250+30+30")
    root.minsize(460, 230)
    _make_tk_window_non_intrusive(root)

    shell = _build_popup_shell(
        root,
        font_family=font_family,
        title="Mode 5 - Xuat theo ngay den",
        subtitle="Nhap khoang Ngay den de xuat file mode5 (dd/mm/yyyy).",
        level="info",
        badge="MODE5",
    )
    outer = shell["body"]
    palette = shell["palette"]

    row_start = tk.Frame(outer, bg="white")
    row_start.pack(fill="x", pady=4)
    tk.Label(row_start, text="Tu ngay:", width=12, anchor="w", bg="white").pack(side="left")
    start_entry = _create_popup_entry(row_start, font_family=font_family)
    start_entry.pack(side="left", fill="x", expand=True)
    start_entry.insert(0, default_start)

    row_end = tk.Frame(outer, bg="white")
    row_end.pack(fill="x", pady=4)
    tk.Label(row_end, text="Den ngay:", width=12, anchor="w", bg="white").pack(side="left")
    end_entry = _create_popup_entry(row_end, font_family=font_family)
    end_entry.pack(side="left", fill="x", expand=True)
    end_entry.insert(0, default_end)

    status_label = tk.Label(
        outer,
        text=f"Nhan Enter de dung mac dinh ngay hom nay. Tu dong sau {effective_timeout}s.",
        fg=palette["muted"],
        bg="white",
        anchor="w",
        justify="left",
    )
    status_label.pack(fill="x", pady=(10, 6))

    def submit(use_default: bool = False):
        if use_default:
            result["start"] = default_start
            result["end"] = default_end
        else:
            result["start"] = start_entry.get().strip() or default_start
            result["end"] = end_entry.get().strip() or default_end
        result["ok"] = True
        try:
            root.destroy()
        except Exception:
            pass

    btn_row = tk.Frame(outer, bg="white")
    btn_row.pack(fill="x")
    pause_state = {"paused": False}

    def toggle_pause() -> None:
        pause_state["paused"] = not pause_state["paused"]
        pause_btn.configure(
            text="Tiep tuc | Resume" if pause_state["paused"] else "Tam ngung | Pause"
        )
        if pause_state["paused"]:
            status_label.configure(text="Da tam ngung dem nguoc | Countdown paused")

    export_btn = _create_popup_button(
        btn_row,
        text="Xuat",
        command=lambda: submit(False),
        font_family=font_family,
        variant="success",
        width=12,
    )
    export_btn.pack(side="left")
    default_btn = _create_popup_button(
        btn_row,
        text="Mac dinh",
        command=lambda: submit(True),
        font_family=font_family,
        variant="primary",
        width=12,
    )
    default_btn.pack(side="left", padx=8)
    pause_btn = _create_popup_button(
        btn_row,
        text="Tam ngung | Pause",
        command=toggle_pause,
        font_family=font_family,
        variant="warning",
        width=16,
    )
    pause_btn.pack(side="left")

    root.bind("<Return>", lambda _e: submit(True))
    root.bind("<KP_Enter>", lambda _e: submit(True))
    root.bind("<Escape>", lambda _e: submit(True))
    root.protocol("WM_DELETE_WINDOW", lambda: submit(True))
    try:
        root.update_idletasks()
        root.deiconify()
    except Exception:
        pass

    def tick(remaining: int) -> None:
        if result["ok"]:
            return
        if remaining <= 0:
            submit(True)
            return
        if pause_state["paused"]:
            root.after(1000, tick, remaining)
            return
        status_label.configure(
            text=f"Nhan Enter de dung mac dinh ngay hom nay. Tu dong sau {remaining}s."
        )
        root.after(1000, tick, remaining - 1)

    root.after(0, tick, max(1, int(effective_timeout)))
    root.mainloop()

    return _build_mode5_date_scope(
        result.get("start", default_start), result.get("end", default_end), source="mode5_popup"
    )


def _row_ngay_den_raw(row: dict) -> str:
    if not isinstance(row, dict):
        return ""
    for key in ("ngay_den_col", "ngay_den", "Ngay den", "ngay den"):
        value = _coerce_excel_text(row.get(key, ""))
        if value:
            return value
    for key, value in row.items():
        key_norm = _date_scope_key(key)
        if key_norm in {"ngayden", "ngaynhan", "ngayvanden"}:
            text = _coerce_excel_text(value)
            if text:
                return text
    return ""


def _row_matches_date_scope(row: dict, scope: Optional[dict]) -> tuple[bool, dict]:
    if not _date_scope_enabled(scope):
        return True, {"status": "all", "raw": "", "date": ""}
    raw_value = _row_ngay_den_raw(row)
    row_date = _parse_date_value(raw_value, default_today=False)
    info = {
        "status": "unknown_date",
        "raw": raw_value,
        "date": "",
        "start_date": scope.get("start_date", ""),
        "end_date": scope.get("end_date", ""),
    }
    if row_date is None:
        return True, info
    info["date"] = row_date.isoformat()
    start_date = _parse_date_value(scope.get("start_date"), default_today=False)
    end_date = _parse_date_value(scope.get("end_date"), default_today=False)
    if start_date and row_date < start_date:
        info["status"] = "before_start"
        return False, info
    if end_date and row_date > end_date:
        info["status"] = "after_end"
        return False, info
    info["status"] = "in_range"
    return True, info


def _filter_rows_by_date_scope(rows: list[dict], scope: Optional[dict]) -> list[dict]:
    if not isinstance(rows, list) or not _date_scope_enabled(scope):
        return list(rows or [])
    filtered: list[dict] = []
    for row in rows:
        keep, _info = _row_matches_date_scope(row, scope)
        if keep:
            filtered.append(row)
    return filtered


def _date_scope_trace_message(scope: dict, info: dict) -> str:
    return (
        f"{info.get('status')} | ngay_den={info.get('date') or info.get('raw') or '?'} | "
        f"range={scope.get('start_date')}..{scope.get('end_date')} | days={scope.get('days')}"
    )


def _date_scope_metadata(scope: dict, info: Optional[dict] = None) -> dict:
    data = {
        "enabled": _date_scope_enabled(scope),
        "mode": scope.get("mode", "all") if isinstance(scope, dict) else "all",
        "days": scope.get("days", 0) if isinstance(scope, dict) else 0,
        "anchor_date": scope.get("anchor_date", "") if isinstance(scope, dict) else "",
        "start_date": scope.get("start_date", "") if isinstance(scope, dict) else "",
        "end_date": scope.get("end_date", "") if isinstance(scope, dict) else "",
        "source": scope.get("source", "") if isinstance(scope, dict) else "",
    }
    if info:
        data["row_status"] = info.get("status", "")
        data["row_ngay_den"] = info.get("date", "") or info.get("raw", "")
    return data


async def _export_extra_mode_files(
    *,
    selected_modes: list[int],
    primary_mode: int,
    mode5_date_scope: Optional[dict],
    mode_rows: dict[int, list[dict]],
    base_excel_name: str,
    task_output_dir: str,
    cloud_cfg: dict,
    cloud_excel_delay: float,
    stage_label: str,
    preferred_paths: Optional[dict[int, str]] = None,
) -> dict[int, str]:
    exported: dict[int, str] = {}
    selected_set = {int(m) for m in (selected_modes or [])}
    for mode_id in sorted(selected_set):
        if mode_id not in {1, 3, 4}:
            continue
        if mode_id == int(primary_mode):
            continue
        rows = list(mode_rows.get(mode_id, []) or [])
        if not rows:
            notify_user(f"[Mode{mode_id}] Bo qua {stage_label}: khong co du lieu.", "WARNING")
            continue
        preferred_path = ""
        if isinstance(preferred_paths, dict):
            preferred_path = str(preferred_paths.get(mode_id, "") or "")
        if preferred_path:
            mode_path = preferred_path
            mode_filename = os.path.basename(mode_path)
        else:
            mode_filename, mode_path = _allocate_mode_excel_name(task_output_dir, base_excel_name, mode_id)
        await export_to_excel_with_filters(rows, task_output_dir, mode_filename, _EXCEL_COLUMNS)
        await _wait_for_cloud_sync_stability(
            mode_path,
            cloud_cfg,
            delay_sec=cloud_excel_delay,
            label=f"{stage_label} export mode{mode_id} {mode_filename}",
        )
        if str(stage_label).lower() == "final":
            audit_path = _write_popup_guard_audit(rows, mode_path)
            if audit_path:
                await _wait_for_cloud_sync_stability(
                    audit_path,
                    cloud_cfg,
                    delay_sec=cloud_excel_delay,
                    label=f"{stage_label} audit mode{mode_id} {os.path.basename(audit_path)}",
                )
        notify_user(f"[Mode{mode_id}] Da xuat: {mode_filename}", "SUCCESS")
        exported[mode_id] = mode_path

    if 5 in selected_set and _date_scope_enabled(mode5_date_scope):
        mode5_source_rows = list(
            mode_rows.get(int(primary_mode), mode_rows.get(1, [])) or mode_rows.get(1, [])
        )
        mode5_rows = _filter_rows_by_date_scope(mode5_source_rows, mode5_date_scope)
        if mode5_rows:
            preferred_path = ""
            if isinstance(preferred_paths, dict):
                preferred_path = str(preferred_paths.get(5, "") or "")
            if preferred_path:
                mode5_path = preferred_path
                mode5_filename = os.path.basename(mode5_path)
            else:
                mode5_filename, mode5_path = _allocate_mode_excel_name(
                    task_output_dir, base_excel_name, 5
                )
            await export_to_excel_with_filters(mode5_rows, task_output_dir, mode5_filename, _EXCEL_COLUMNS)
            await _wait_for_cloud_sync_stability(
                mode5_path,
                cloud_cfg,
                delay_sec=cloud_excel_delay,
                label=f"{stage_label} export mode5 {mode5_filename}",
            )
            if str(stage_label).lower() == "final":
                audit_path = _write_popup_guard_audit(mode5_rows, mode5_path)
                if audit_path:
                    await _wait_for_cloud_sync_stability(
                        audit_path,
                        cloud_cfg,
                        delay_sec=cloud_excel_delay,
                        label=f"{stage_label} audit mode5 {os.path.basename(audit_path)}",
                    )
            notify_user(
                f"[Mode5] Da xuat: {mode5_filename} | Ngay den {mode5_date_scope.get('start_date')}..{mode5_date_scope.get('end_date')}",
                "SUCCESS",
            )
            exported[5] = mode5_path
        else:
            notify_user(
                f"[Mode5] Khong co du lieu trong khoang {mode5_date_scope.get('start_date')}..{mode5_date_scope.get('end_date')}.",
                "WARNING",
            )

    return exported


async def _sort_table_by_ngay_den(scope, *, descending: bool = True) -> dict:
    direction = "desc" if descending else "asc"
    js = """
        ([tableSel, dir]) => {
            const normalize = (value) => String(value || '')
                .normalize('NFD')
                .replace(/[\\u0300-\\u036f]/g, '')
                .toLowerCase()
                .replace(/[^a-z0-9]+/g, '');
            const tables = Array.from(new Set([
                document.querySelector(tableSel),
                document.querySelector('table.dataTable'),
                document.querySelector('table')
            ].filter(Boolean)));
            for (const table of tables) {
                const headers = Array.from(table.querySelectorAll('thead th'));
                let index = -1;
                for (let i = 0; i < headers.length; i++) {
                    const text = normalize(headers[i].innerText || headers[i].textContent || '');
                    if (text.includes('ngayden') || text.includes('ngaynhan') || text.includes('ngayvanden')) {
                        index = i;
                        break;
                    }
                }
                if (index < 0) continue;
                try {
                    const jq = window.jQuery || window.$;
                    if (jq && jq.fn && jq.fn.dataTable && jq.fn.dataTable.isDataTable(table)) {
                        const api = jq(table).DataTable();
                        api.order([index, dir]).draw(false);
                        return { ok: true, method: 'datatable_order', columnIndex: index, direction: dir };
                    }
                } catch (e) {}
                const header = headers[index];
                if (!header) continue;
                header.click();
                const sortState = String(
                    header.getAttribute('aria-sort') ||
                    header.className ||
                    header.getAttribute('class') ||
                    ''
                ).toLowerCase();
                if (dir === 'desc' && sortState.includes('asc')) header.click();
                if (dir === 'asc' && sortState.includes('desc')) header.click();
                return { ok: true, method: 'header_click', columnIndex: index, direction: dir };
            }
            return { ok: false, reason: 'ngay_den_header_not_found' };
        }
    """
    try:
        result = await scope.evaluate(js, ["#dt_basic", direction])
        await asyncio.sleep(1.0)
        return result if isinstance(result, dict) else {"ok": False, "reason": "invalid_result"}
    except Exception as exc:
        return {"ok": False, "reason": str(exc)}


def _parse_bot_metadata(raw_value) -> dict:
    """Parse the stored Bot_Metadata JSON safely."""
    text = _coerce_excel_text(raw_value)
    if not text:
        return {}
    try:
        parsed = json.loads(text)
        return parsed if isinstance(parsed, dict) else {}
    except Exception:
        return {}


def _excel_header_key(value) -> str:
    text = _coerce_excel_text(value)
    if not text:
        return ""
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch)).lower()
    return re.sub(r"[^a-z0-9]+", "", text)


def _excel_series_text(row, *names) -> str:
    for name in names:
        value = _coerce_excel_text(row.get(name, ""))
        if value:
            return value

    wanted = {_excel_header_key(name) for name in names if _excel_header_key(name)}
    if not wanted:
        return ""
    for col in getattr(row, "index", []):
        if _excel_header_key(col) in wanted:
            value = _coerce_excel_text(row.get(col, ""))
            if value:
                return value
    return ""


def _excel_download_path_text(row) -> str:
    """Prefer the real stored path/formula; only fall back to visible label text."""
    stored = _excel_series_text(
        row,
        "download_path",
        "ÄÆ°á»ng dáº«n file lÆ°u",
        "Ã„ÂÃ†Â°Ã¡Â»Âng dÃ¡ÂºÂ«n file lÃ†Â°u",
        "bundle_download_path",
    )
    if stored:
        return stored
    visible_keys = {"filedownload", "downloadfile", "taifile", "filetai", "duongdanfileluu"}
    for col in getattr(row, "index", []):
        header_key = _excel_header_key(col)
        if header_key in visible_keys:
            return _coerce_excel_text(row.get(col, ""))
    return ""


def _excel_tracelog_text(row) -> str:
    """Read visible tracelog first so clearing it forces a re-download."""
    for col in getattr(row, "index", []):
        if _excel_header_key(col) == "tracelog":
            return _coerce_excel_text(row.get(col, ""))
    return _excel_series_text(row, "__full_internal_tracelog", "tracelog", "Tracelog")


def _existing_excel_skip_signature_from_values(
    so_den: object,
    hinh_thuc: object,
    ky_hieu: object,
    co_quan: object,
) -> str:
    """Business key for fast skip: so_den + form + symbol + issuing agency."""
    parts = [
        _normalize(_coerce_excel_text(so_den)),
        _normalize(_coerce_excel_text(hinh_thuc)),
        _normalize(_coerce_excel_text(ky_hieu)),
        _normalize(_coerce_excel_text(co_quan)),
    ]
    return "|".join(parts) if all(parts) else ""


def _existing_excel_skip_signature(row) -> str:
    """Return the rerun skip key from either a scraped row dict or an Excel row."""
    hinh_thuc = (
        infer_document_form_from_record(row)
        if isinstance(row, dict)
        else _excel_series_text(
            row, "HÃ¬nh thá»©c", "HÃƒÂ¬nh thÃ¡Â»Â©c", "hinh_thuc_col", "hinh_thuc"
        )
    )
    if isinstance(row, dict):
        return _existing_excel_skip_signature_from_values(
            row.get("so_den", row.get("Sá»‘ Ä‘áº¿n", row.get("SÃ¡Â»â€˜ Ã„â€˜Ã¡ÂºÂ¿n", ""))),
            hinh_thuc
            or row.get("hinh_thuc_col", row.get("HÃ¬nh thá»©c", row.get("HÃƒÂ¬nh thÃ¡Â»Â©c", ""))),
            row.get("so_ky_hieu_col", row.get("kÃ½ hiá»‡u", row.get("kÃƒÂ½ hiÃ¡Â»â€¡u", ""))),
            row.get(
                "don_vi_ban_hanh_col",
                row.get("cÆ¡ quan ban hÃ nh", row.get("cÃ†Â¡ quan ban hÃƒÂ nh", "")),
            ),
        )
    return _existing_excel_skip_signature_from_values(
        _excel_series_text(row, "Sá»‘ Ä‘áº¿n", "SÃ¡Â»â€˜ Ã„â€˜Ã¡ÂºÂ¿n", "so_den"),
        hinh_thuc,
        _excel_series_text(
            row,
            "kÃ½ hiá»‡u",
            "kÃƒÂ½ hiÃ¡Â»â€¡u",
            "Sá»‘ kÃ½ hiá»‡u",
            "SÃ¡Â»â€˜ kÃƒÂ½ hiÃ¡Â»â€¡u",
            "so_ky_hieu_col",
        ),
        _excel_series_text(
            row,
            "cÆ¡ quan ban hÃ nh",
            "cÃ†Â¡ quan ban hÃƒÂ nh",
            "CÆ¡ quan ban hÃ nh",
            "CÃ†Â¡ quan ban hÃƒÂ nh",
            "don_vi_ban_hanh_col",
        ),
    )


def _row_business_identity_key_from_values(so_den: object, ky_hieu: object) -> str:
    so_den_norm = _normalize(_coerce_excel_text(so_den))
    ky_hieu_norm = _normalize(_coerce_excel_text(ky_hieu))
    if not (so_den_norm and ky_hieu_norm):
        return ""
    return f"biz2|{so_den_norm}|{ky_hieu_norm}"


def _row_business_identity_key_with_agency_from_values(
    so_den: object,
    ky_hieu: object,
    co_quan: object,
) -> str:
    base_key = _row_business_identity_key_from_values(so_den, ky_hieu)
    agency_norm = _normalize(_coerce_excel_text(co_quan))
    if not (base_key and agency_norm):
        return ""
    return f"{base_key}|{agency_norm}"


def _row_business_identity_key(row) -> str:
    if isinstance(row, dict):
        return _row_business_identity_key_from_values(
            row.get("so_den", row.get("Số đến", row.get("Sá»‘ Ä‘áº¿n", ""))),
            row.get("so_ky_hieu_col", row.get("ký hiệu", row.get("Số ký hiệu", ""))),
        )
    return _row_business_identity_key_from_values(
        _excel_series_text(row, "Số đến", "Sá»‘ Ä‘áº¿n", "SÃ¡Â»â€˜ Ã„â€˜Ã¡ÂºÂ¿n", "so_den"),
        _excel_series_text(
            row,
            "ký hiệu",
            "kÃ½ hiá»‡u",
            "Số ký hiệu",
            "Sá»‘ kÃ½ hiá»‡u",
            "SÃ¡Â»â€˜ kÃƒÂ½ hiÃ¡Â»â€¡u",
            "so_ky_hieu_col",
        ),
    )


def _row_business_identity_key_with_agency(row) -> str:
    if isinstance(row, dict):
        return _row_business_identity_key_with_agency_from_values(
            row.get("so_den", row.get("Số đến", row.get("Sá»‘ Ä‘áº¿n", ""))),
            row.get("so_ky_hieu_col", row.get("ký hiệu", row.get("Số ký hiệu", ""))),
            row.get(
                "don_vi_ban_hanh_col",
                row.get("cơ quan ban hành", row.get("Cơ quan ban hành", "")),
            ),
        )
    return _row_business_identity_key_with_agency_from_values(
        _excel_series_text(row, "Số đến", "Sá»‘ Ä‘áº¿n", "SÃ¡Â»â€˜ Ã„â€˜Ã¡ÂºÂ¿n", "so_den"),
        _excel_series_text(
            row,
            "ký hiệu",
            "kÃ½ hiá»‡u",
            "Số ký hiệu",
            "Sá»‘ kÃ½ hiá»‡u",
            "SÃ¡Â»â€˜ kÃƒÂ½ hiÃ¡Â»â€¡u",
            "so_ky_hieu_col",
        ),
        _excel_series_text(
            row,
            "cơ quan ban hành",
            "cÆ¡ quan ban hÃ nh",
            "Cơ quan ban hành",
            "CÃ†Â¡ quan ban hÃƒÂ nh",
            "don_vi_ban_hanh_col",
        ),
    )


def _row_merge_identity_key(row) -> str:
    return (
        _row_business_identity_key(row)
        or _row_business_identity_key_with_agency(row)
        or _coerce_excel_text((row or {}).get("tridrecord"))
        or _coerce_excel_text((row or {}).get("flyid"))
        or _existing_excel_skip_signature(row)
        or _coerce_excel_text((row or {}).get("Record_ID"))
        or _coerce_excel_text((row or {}).get("Record ID"))
    )


def _coerce_page_number(value) -> Optional[int]:
    """Parse a 1-based DataTable page number from Excel metadata."""
    text = _coerce_excel_text(value)
    if not text:
        return None
    try:
        page = int(float(text))
    except Exception:
        return None
    return page if page > 0 else None


def _coerce_nonneg_int(value) -> Optional[int]:
    """Parse a non-negative integer from Excel metadata."""
    text = _coerce_excel_text(value)
    if not text:
        return None
    try:
        num = int(float(text))
    except Exception:
        return None
    return num if num >= 0 else None


def _record_id_ordinal(record_id: object) -> Optional[int]:
    """Extract the original 1-based scrape ordinal from Record_ID like yy.m.dd.664.VBDEN."""
    text = _coerce_excel_text(record_id)
    match = re.match(r"^\d{2}\.\d{1,2}\.\d{1,2}\.(\d+)", text)
    if not match:
        return None
    try:
        value = int(match.group(1))
    except Exception:
        return None
    return value if value > 0 else None


def _excel_series_to_task_row(row) -> dict:
    """Convert a preserved Excel row back to the internal row shape used by download."""
    record_id = _excel_series_text(
        row,
        "__full_internal_record_id",
        "Record ID",
        "Record_ID",
        "record_id",
    )
    excel_meta = _parse_bot_metadata(_excel_series_text(row, "Bot_Metadata"))
    page_scraped = _coerce_page_number(
        _excel_series_text(row, "page_scraped")
    ) or _coerce_page_number(excel_meta.get("page_scraped", ""))
    page_row_index = _coerce_nonneg_int(
        _excel_series_text(row, "page_row_index")
    ) or _coerce_nonneg_int(excel_meta.get("page_row_index", ""))
    raw_row_order = _coerce_nonneg_int(
        _excel_series_text(row, "raw_row_order")
    ) or _coerce_nonneg_int(excel_meta.get("raw_row_order", ""))
    ordinal = _record_id_ordinal(record_id)
    # Record_ID ordinal is a last-resort helper for page positioning only.
    # Never derive business so_den from Record_ID; so_den must remain the real portal value.
    if ordinal and (page_scraped is None or page_row_index is None or raw_row_order is None):
        reconstructed_raw_order = ordinal - 1
        raw_row_order = raw_row_order if raw_row_order is not None else reconstructed_raw_order
        page_scraped = (
            page_scraped if page_scraped is not None else (reconstructed_raw_order // 10) + 1
        )
        page_row_index = (
            page_row_index if page_row_index is not None else reconstructed_raw_order % 10
        )
    trid_value = _excel_series_text(row, "tridrecord") or _coerce_excel_text(
        excel_meta.get("tridrecord", "")
    )
    fly_value = _excel_series_text(row, "flyid") or _coerce_excel_text(excel_meta.get("flyid", ""))
    delete_value = _row_delete_data_value(row)
    meta_payload = dict(excel_meta or {})
    if page_scraped is not None:
        meta_payload.setdefault("page_scraped", page_scraped)
    if page_row_index is not None:
        meta_payload.setdefault("page_row_index", page_row_index)
    if raw_row_order is not None:
        meta_payload.setdefault("raw_row_order", raw_row_order)
    if ordinal is not None:
        meta_payload.setdefault("record_id_ordinal", ordinal)
        meta_payload.setdefault("page_metadata_source", "page_position_reconstruct_from_record_id")
    if trid_value:
        meta_payload.setdefault("tridrecord", trid_value)
    if fly_value:
        meta_payload.setdefault("flyid", fly_value)

    task_row = {
        "Record_ID": record_id,
        "so_den": _excel_series_text(
            row, "Số đến", "Sá»‘ Ä‘áº¿n", "SÃ¡Â»â€˜ Ã„â€˜Ã¡ÂºÂ¿n", "so_den", "so_den_col"
        ),
        "hinh_thuc_col": _excel_series_text(
            row, "Hình thức", "HÃ¬nh thá»©c", "HÃƒÂ¬nh thÃ¡Â»Â©c", "hinh_thuc_col"
        ),
        "so_ky_hieu_col": _excel_series_text(
            row,
            "ký hiệu",
            "kÃ½ hiá»‡u",
            "kÃƒÂ½ hiÃ¡Â»â€¡u",
            "Số ký hiệu",
            "Sá»‘ kÃ½ hiá»‡u",
            "SÃ¡Â»â€˜ kÃƒÂ½ hiÃ¡Â»â€¡u",
            "so_ky_hieu_col",
        ),
        "ngay_van_ban_col": _excel_series_text(
            row,
            "ngày ban hành",
            "Ngày ban hành",
            "ngÃ y ban hÃ nh",
            "NgÃ y ban hÃ nh",
            "NgÃƒÂ y ban hÃƒÂ nh",
            "ngay_van_ban_col",
        ),
        "ngay_den_col": _excel_series_text(
            row,
            "ngày đến",
            "Ngày đến",
            "ngÃ y Ä‘áº¿n",
            "NgÃ y Ä‘áº¿n",
            "NgÃƒÂ y Ã„â€˜Ã¡ÂºÂ¿n",
            "ngay_den_col",
        ),
        "don_vi_ban_hanh_col": _excel_series_text(
            row,
            "cơ quan ban hành",
            "Cơ quan ban hành",
            "cÆ¡ quan ban hÃ nh",
            "CÆ¡ quan ban hÃ nh",
            "cÃ†Â¡ quan ban hÃƒÂ nh",
            "CÃ†Â¡ quan ban hÃƒÂ nh",
            "don_vi_ban_hanh_col",
        ),
        "trich_yeu_col": _excel_series_text(
            row,
            "trích yếu",
            "Trích yếu",
            "trÃ­ch yáº¿u",
            "TrÃ­ch yáº¿u",
            "TrÃƒÂ­ch yÃ¡ÂºÂ¿u",
            "trich_yeu_col",
        ),
        "han_xu_ly_col": _excel_series_text(
            row,
            "hạn xử lý",
            "Hạn xử lý",
            "háº¡n xá»­ lÃ½",
            "Háº¡n xá»­ lÃ½",
            "HÃ¡ÂºÂ¡n xÃ¡Â»Â­ lÃƒÂ½",
            "han_xu_ly_col"
        ),
        "deadline_days_display": _excel_series_text(
            row, "Sá»‘ ngÃ y xá»­ lÃ½", "deadline_days_display"
        ),
        "linh_vuc_col": _excel_series_text(row, "LÄ©nh vá»±c", "LÃ„Â©nh vÃ¡Â»Â±c", "linh_vuc_col"),
        "chon_tai_file": _excel_series_text(
            row, "Chá»n táº£i file (x)", "ChÃ¡Â»Ân tÃ¡ÂºÂ£i file (x)", "chon_tai_file"
        )
        or "x",
        "ly_do_ket_thuc_vb_col": _excel_series_text(
            row,
            "__full_internal_ly_do_ket_thuc_van_ban",
            "lÃ­ do káº¿t thÃºc vÄƒn báº£n",
            "lÃ½ do káº¿t thÃºc vÄƒn báº£n",
            "LÃ„Â© do kÃ¡ÂºÂ¿t thÃƒÂºc vÃ„Æ’n bÃ¡ÂºÂ£n",
            "LÃƒÂ½ do kÃ¡ÂºÂ¿t thÃƒÂºc vÃ„Æ’n bÃ¡ÂºÂ£n",
            "ly_do_ket_thuc_vb_col",
        ),
        "tra_lai_vb_col": _excel_series_text(
            row,
            "Trả lại VB",
            "Tra lai VB",
            "tra_lai_vb_col",
        ),
        "chuyen_xu_ly_col": _excel_series_text(
            row,
            "Chuyển xử lý",
            "Chuyen xu ly",
            "Chuyá»ƒn vÄƒn báº£n",
            "chuyen_xu_ly_col",
            "chuyen_van_ban_col",
        ),
        "van_ban_tra_loi_col": _excel_series_text(
            row,
            "Văn bản trả lời",
            "Van ban tra loi",
            "van_ban_tra_loi_col",
        ),
        "tracelog": _excel_tracelog_text(row),
        "download_path": _excel_download_path_text(row),
        "delete_data": delete_value,
        "Xoá dữ liệu": delete_value,
        "XoÃ¡ dá»¯ liá»‡u": delete_value,
        "tridrecord": trid_value,
        "flyid": fly_value,
        "page_scraped": page_scraped,
        "page_row_index": page_row_index,
        "raw_row_order": raw_row_order,
        "Bot_Metadata": json.dumps(meta_payload, ensure_ascii=False) if meta_payload else "{}",
    }
    return _sync_excel_row_fields(task_row)


def _merge_download_row_with_excel_override(source_row: Optional[dict], excel_row: dict) -> dict:
    """Keep scrape identity stable while still honoring user edits from Excel."""
    excel_task_row = _sync_excel_row_fields(dict(excel_row or {}))
    if not source_row:
        return excel_task_row

    merged_row = dict(source_row)
    text_identity_fields = (
        "Record_ID",
        "so_den",
        "hinh_thuc_col",
        "so_ky_hieu_col",
        "ngay_van_ban_col",
        "ngay_den_col",
        "don_vi_ban_hanh_col",
        "trich_yeu_col",
        "han_xu_ly_col",
        "deadline_days_display",
        "linh_vuc_col",
        "tridrecord",
        "flyid",
    )
    for key in text_identity_fields:
        excel_value = _coerce_excel_text(excel_task_row.get(key, ""))
        if excel_value:
            merged_row[key] = excel_value

    editable_fields = (
        "chon_tai_file",
        "ly_do_ket_thuc_vb_col",
        "tra_lai_vb_col",
        "chuyen_xu_ly_col",
        "van_ban_tra_loi_col",
        "tracelog",
        "download_path",
        "delete_data",
        "Xoá dữ liệu",
        "XoÃ¡ dá»¯ liá»‡u",
    )
    for key in editable_fields:
        if key in excel_task_row:
            merged_row[key] = excel_task_row.get(key, "")

    for key in ("page_scraped", "page_row_index", "raw_row_order"):
        excel_value = excel_task_row.get(key)
        if excel_value not in (None, ""):
            merged_row[key] = excel_value

    source_meta = _parse_bot_metadata(source_row.get("Bot_Metadata", "{}"))
    excel_meta = _parse_bot_metadata(excel_task_row.get("Bot_Metadata", "{}"))
    merged_meta = dict(source_meta)
    merged_meta.update(excel_meta)
    if merged_row.get("page_scraped") not in (None, ""):
        merged_meta["page_scraped"] = merged_row.get("page_scraped")
    if merged_row.get("page_row_index") not in (None, ""):
        merged_meta["page_row_index"] = merged_row.get("page_row_index")
    if merged_row.get("raw_row_order") not in (None, ""):
        merged_meta["raw_row_order"] = merged_row.get("raw_row_order")
    if _coerce_excel_text(merged_row.get("tridrecord", "")):
        merged_meta["tridrecord"] = _coerce_excel_text(merged_row.get("tridrecord", ""))
    if _coerce_excel_text(merged_row.get("flyid", "")):
        merged_meta["flyid"] = _coerce_excel_text(merged_row.get("flyid", ""))
    merged_row["Bot_Metadata"] = json.dumps(merged_meta, ensure_ascii=False) if merged_meta else "{}"
    return _sync_excel_row_fields(merged_row)


def _portal_position_snapshot(row: Optional[dict]) -> dict:
    if not isinstance(row, dict):
        return {"page_scraped": None, "page_row_index": None, "raw_row_order": None}
    meta = _parse_bot_metadata(row.get("Bot_Metadata", "{}"))
    return {
        "page_scraped": _coerce_page_number(row.get("page_scraped"))
        or _coerce_page_number(meta.get("page_scraped", "")),
        "page_row_index": _coerce_nonneg_int(row.get("page_row_index"))
        or _coerce_nonneg_int(meta.get("page_row_index", "")),
        "raw_row_order": _coerce_nonneg_int(row.get("raw_row_order"))
        or _coerce_nonneg_int(meta.get("raw_row_order", "")),
    }


def _new_portal_position_probe() -> dict:
    return {
        "matched": 0,
        "same_page": 0,
        "same_slot": 0,
        "moved_page": 0,
        "page_delta_sum": 0,
        "max_page_delta": 0,
        "sample_moves": [],
    }


def _update_portal_position_probe(
    probe: Optional[dict],
    *,
    signature: str,
    current_row: Optional[dict],
    reference_row: Optional[dict],
) -> None:
    if not isinstance(probe, dict):
        return
    current_pos = _portal_position_snapshot(current_row)
    reference_pos = _portal_position_snapshot(reference_row)
    current_page = current_pos.get("page_scraped")
    reference_page = reference_pos.get("page_scraped")
    if current_page is None or reference_page is None:
        return
    probe["matched"] = int(probe.get("matched", 0) or 0) + 1
    page_delta = abs(int(current_page) - int(reference_page))
    probe["page_delta_sum"] = int(probe.get("page_delta_sum", 0) or 0) + page_delta
    probe["max_page_delta"] = max(int(probe.get("max_page_delta", 0) or 0), page_delta)
    if page_delta == 0:
        probe["same_page"] = int(probe.get("same_page", 0) or 0) + 1
    else:
        probe["moved_page"] = int(probe.get("moved_page", 0) or 0) + 1
        samples = probe.setdefault("sample_moves", [])
        if isinstance(samples, list) and len(samples) < 5:
            samples.append(
                {
                    "signature": signature[:120],
                    "from_page": reference_page,
                    "to_page": current_page,
                    "from_row": reference_pos.get("page_row_index"),
                    "to_row": current_pos.get("page_row_index"),
                }
            )
    current_slot = current_pos.get("page_row_index")
    reference_slot = reference_pos.get("page_row_index")
    if (
        current_slot is not None
        and reference_slot is not None
        and int(current_slot) == int(reference_slot)
    ):
        probe["same_slot"] = int(probe.get("same_slot", 0) or 0) + 1


def _portal_position_probe_summary(probe: Optional[dict]) -> dict:
    probe = probe if isinstance(probe, dict) else {}
    matched = int(probe.get("matched", 0) or 0)
    same_page = int(probe.get("same_page", 0) or 0)
    moved_page = int(probe.get("moved_page", 0) or 0)
    same_slot = int(probe.get("same_slot", 0) or 0)
    max_page_delta = int(probe.get("max_page_delta", 0) or 0)
    page_delta_sum = int(probe.get("page_delta_sum", 0) or 0)
    drift_ratio = (moved_page / matched) if matched > 0 else 0.0
    avg_page_delta = (page_delta_sum / matched) if matched > 0 else 0.0
    extra_pages = 0
    if matched >= 3:
        if drift_ratio >= 0.25 or max_page_delta >= 2:
            extra_pages = 2
        if drift_ratio >= 0.40 or max_page_delta >= 4:
            extra_pages = 4
    return {
        "matched": matched,
        "same_page": same_page,
        "same_slot": same_slot,
        "moved_page": moved_page,
        "drift_ratio": round(drift_ratio, 3),
        "avg_page_delta": round(avg_page_delta, 3),
        "max_page_delta": max_page_delta,
        "extra_pages": extra_pages,
        "sample_moves": list(probe.get("sample_moves", []) or []),
    }


def _merge_master_and_new_rows(master_rows: list[dict], new_rows: list[dict]) -> list[dict]:
    """Prefer freshly scraped business identity while preserving user-editable Excel fields."""
    merged: list[dict] = []
    seen: set[str] = set()

    def _row_key(row: dict) -> str:
        return _row_merge_identity_key(row)

    editable_fields = (
        "chon_tai_file",
        "ly_do_ket_thuc_vb_col",
        "tra_lai_vb_col",
        "chuyen_xu_ly_col",
        "van_ban_tra_loi_col",
        "tracelog",
        "download_path",
        "delete_data",
        "Xoá dữ liệu",
        "XoÃ¡ dá»¯ liá»‡u",
        "status",
    )
    identity_fill_fields = (
        "Record_ID",
        "so_den",
        "hinh_thuc_col",
        "so_ky_hieu_col",
        "ngay_van_ban_col",
        "ngay_den_col",
        "don_vi_ban_hanh_col",
        "trich_yeu_col",
        "han_xu_ly_col",
        "deadline_days_display",
        "linh_vuc_col",
        "tridrecord",
        "flyid",
        "page_scraped",
        "page_row_index",
        "raw_row_order",
    )

    master_by_key: dict[str, dict] = {}
    master_order: list[str] = []
    for row in master_rows:
        key = _row_key(row)
        if not key or key in master_by_key:
            continue
        master_by_key[key] = dict(row)
        master_order.append(key)

    new_by_key: dict[str, dict] = {}
    new_order: list[str] = []
    passthrough_rows: list[dict] = []
    for row in new_rows:
        key = _row_key(row)
        if not key:
            passthrough_rows.append(_sync_excel_row_fields(dict(row)))
            continue
        if key not in new_by_key:
            new_order.append(key)
        new_by_key[key] = dict(row)

    ordered_keys = master_order + [key for key in new_order if key not in master_by_key]
    for key in ordered_keys:
        master_row = master_by_key.get(key, {})
        fresh_row = new_by_key.get(key, {})
        if fresh_row and master_row:
            merged_row = dict(fresh_row)
            for field in identity_fill_fields:
                if merged_row.get(field) in (None, "", []):
                    master_value = master_row.get(field)
                    if master_value not in (None, "", []):
                        merged_row[field] = master_value
            for field in editable_fields:
                if field in master_row:
                    merged_row[field] = master_row.get(field, "")
            merged_meta = _parse_bot_metadata(master_row.get("Bot_Metadata", "{}"))
            merged_meta.update(_parse_bot_metadata(fresh_row.get("Bot_Metadata", "{}")))
            if merged_meta:
                merged_row["Bot_Metadata"] = json.dumps(merged_meta, ensure_ascii=False)
            row = merged_row
        else:
            row = fresh_row or master_row
        if not row:
            continue
        _sync_excel_row_fields(row)
        merged.append(row)
        seen.add(key)

    for row in passthrough_rows:
        key = _row_key(row)
        if key and key in seen:
            continue
        merged.append(row)
        if key:
            seen.add(key)
    return merged


def _merge_export_rows_with_latest_results(
    base_rows: list[dict], updated_rows: list[dict]
) -> list[dict]:
    """Keep the full export surface, then overlay the newest per-row download results."""
    merged: list[dict] = []
    seen: set[str] = set()

    def _row_key(row: dict) -> str:
        return _row_merge_identity_key(row)

    updated_by_key: dict[str, dict] = {}
    passthrough_updates: list[dict] = []
    for row in updated_rows or []:
        normalized_row = _sync_excel_row_fields(dict(row or {}))
        key = _row_key(normalized_row)
        if not key:
            passthrough_updates.append(normalized_row)
            continue
        updated_by_key[key] = normalized_row

    for row in base_rows or []:
        normalized_base = _sync_excel_row_fields(dict(row or {}))
        key = _row_key(normalized_base)
        latest_row = updated_by_key.get(key) if key else None
        if latest_row:
            merged_row = dict(normalized_base)
            merged_row.update(latest_row)
            base_meta = _parse_bot_metadata(normalized_base.get("Bot_Metadata", "{}"))
            latest_meta = _parse_bot_metadata(latest_row.get("Bot_Metadata", "{}"))
            merged_meta = dict(base_meta)
            merged_meta.update(latest_meta)
            if merged_meta:
                merged_row["Bot_Metadata"] = json.dumps(merged_meta, ensure_ascii=False)
            merged.append(_sync_excel_row_fields(merged_row))
            seen.add(key)
        else:
            merged.append(normalized_base)
            if key:
                seen.add(key)

    for row in passthrough_updates:
        merged.append(row)

    for key, row in updated_by_key.items():
        if key in seen:
            continue
        merged.append(row)
        seen.add(key)

    return merged


def _remember_row_on_portal_surface(
    row: dict,
    *,
    signatures: set[str],
    portal_ids: set[str],
    business_keys: set[tuple[str, str]],
) -> None:
    if not isinstance(row, dict):
        return
    sig = _existing_excel_skip_signature(row)
    if sig:
        signatures.add(sig)
    portal_id = _coerce_excel_text(row.get("tridrecord")) or _coerce_excel_text(row.get("flyid"))
    if portal_id:
        portal_ids.add(portal_id)
    key_so_den = _normalize(str(row.get("so_den", "") or ""))
    key_symbol = _normalize(str(row.get("so_ky_hieu_col", "") or ""))
    if key_so_den and key_symbol:
        business_keys.add((key_so_den, key_symbol))


def _row_portal_identity(row: Optional[dict]) -> str:
    if not isinstance(row, dict):
        return ""
    portal_id = _coerce_excel_text(row.get("tridrecord")) or _coerce_excel_text(row.get("flyid"))
    return _normalize(portal_id)


def _row_matches_portal_surface(
    row: dict,
    *,
    signatures: set[str],
    portal_ids: set[str],
    business_keys: set[tuple[str, str]],
) -> bool:
    if not isinstance(row, dict):
        return False
    sig = _existing_excel_skip_signature(row)
    key_so_den = _normalize(str(row.get("so_den", "") or ""))
    key_symbol = _normalize(str(row.get("so_ky_hieu_col", "") or ""))
    if key_so_den and key_symbol:
        if (key_so_den, key_symbol) in business_keys:
            return True
        return bool(sig and sig in signatures)
    if sig and sig in signatures:
        return True
    portal_id = _row_portal_identity(row)
    return bool(portal_id and portal_id in portal_ids)


def _filter_rows_to_portal_surface(
    rows: list[dict],
    *,
    signatures: set[str],
    portal_ids: set[str],
    business_keys: set[tuple[str, str]],
) -> list[dict]:
    if not rows:
        return []
    filtered: list[dict] = []
    for row in rows:
        if _row_matches_portal_surface(
            row,
            signatures=signatures,
            portal_ids=portal_ids,
            business_keys=business_keys,
        ):
            filtered.append(row)
    return filtered


def _log_business_field_density(label: str, rows: list[dict]) -> None:
    total = len(rows or [])
    if total <= 0:
        logger.info("[BusinessDensity] %s total=0", label)
        return

    def _count(field: str) -> int:
        return sum(1 for row in rows if _coerce_excel_text((row or {}).get(field, "")))

    logger.info(
        "[BusinessDensity] %s total=%s so_den=%s so_ky_hieu=%s trich_yeu=%s agency=%s ngay_den=%s trid=%s",
        label,
        total,
        _count("so_den"),
        _count("so_ky_hieu_col"),
        _count("trich_yeu_col"),
        _count("don_vi_ban_hanh_col"),
        _count("ngay_den_col"),
        _count("tridrecord"),
    )


_DATATABLE_PAGE_HINT: Optional[int] = None


def _parse_int_like(value) -> Optional[int]:
    """Parse UI counts like 675, 1.234, or 1,234 into an int."""
    text = _coerce_excel_text(value)
    if not text:
        return None
    digits = re.sub(r"[^\d]", "", text)
    if not digits:
        return None
    try:
        parsed = int(digits)
    except Exception:
        return None
    return parsed if parsed >= 0 else None


def _display_count(value: Optional[int] | str) -> str:
    parsed = _parse_int_like(value)
    if parsed is None:
        return "???"
    return f"{parsed:,}".replace(",", ".")


async def _datatable_processing_idle(
    scope, table_sel: str = "#dt_basic", timeout: int = 8000
) -> None:
    try:
        await scope.wait_for_function(
            f"""
            () => {{
                const p = document.querySelector('{table_sel}_processing');
                if (p && p.style.display !== 'none') return false;
                const tb = document.querySelector('{table_sel} tbody');
                return !!tb && tb.querySelectorAll('tr:not(.dataTables_empty)').length > 0;
            }}
            """,
            timeout=timeout,
        )
    except Exception:
        await asyncio.sleep(1.0)


async def _read_datatable_totals(
    scope, table_sel: str = "#dt_basic"
) -> tuple[Optional[int], Optional[int], str]:
    """
    Read the total records shown by the portal UI.

    Priority:
    1. DataTables API page.info(), because it survives ASP.X layout changes.
    2. DOM .dataTables_info text, parsing the last number as total records.
    """
    js = """
        ([sel]) => {
            const parseNums = (text) => {
                const matches = String(text || '').match(/[0-9][0-9.,]*/g) || [];
                return matches.map(x => parseInt(String(x).replace(/[^0-9]/g, ''), 10))
                    .filter(x => Number.isFinite(x));
            };
            const table =
                document.querySelector(sel) ||
                document.querySelector('table.dataTable') ||
                document.querySelector('table.table') ||
                document.querySelector('table');
            const bodyRows = table
                ? table.querySelectorAll('tbody tr:not(.dataTables_empty)').length
                : 0;
            const jq = window.jQuery || window.$;
            if (table && jq && jq.fn && jq.fn.dataTable) {
                try {
                    const dt = jq(table).DataTable();
                    if (dt && typeof dt.page === 'function' && typeof dt.page.info === 'function') {
                        const info = dt.page.info();
                        const total = Number.isFinite(info.recordsDisplay)
                            ? info.recordsDisplay
                            : (Number.isFinite(info.recordsTotal) ? info.recordsTotal : null);
                        const pages = Number.isFinite(info.pages) ? info.pages : null;
                        const len = Number.isFinite(info.length) ? info.length : null;
                        if (bodyRows > 0 && (!Number.isFinite(total) || total <= 0)) {
                            return {
                                total: null,
                                pages: null,
                                pageLength: len,
                                infoText: JSON.stringify(info),
                                source: 'datatable_api_inconsistent'
                            };
                        }
                        return {
                            total,
                            pages,
                            pageLength: len,
                            infoText: JSON.stringify(info),
                            source: 'datatable_api'
                        };
                    }
                } catch(e) {}
            }
            const infoNode =
                document.querySelector(sel + '_info') ||
                document.querySelector('.dataTables_info');
            const infoText = infoNode ? (infoNode.innerText || infoNode.textContent || '') : '';
            const nums = parseNums(infoText);
            if (nums.length) {
                const total = nums[nums.length - 1];
                let pageLength = null;
                if (nums.length >= 2 && nums[1] >= nums[0]) {
                    pageLength = nums[1] - nums[0] + 1;
                }
                if (bodyRows > 0 && total <= 0) {
                    return {
                        total: null,
                        pages: null,
                        pageLength,
                        infoText,
                        source: 'dom_info_inconsistent'
                    };
                }
                return {
                    total,
                    pages: pageLength ? Math.ceil(total / pageLength) : null,
                    pageLength,
                    infoText,
                    source: 'dom_info'
                };
            }
            return {
                total: null,
                pages: null,
                pageLength: null,
                infoText,
                source: bodyRows > 0 ? 'rows_visible_total_missing' : 'missing'
            };
        }
    """
    for candidate in _datatable_scope_targets(scope):
        try:
            raw = await candidate.evaluate(js, [table_sel])
        except Exception:
            continue
        if not isinstance(raw, dict):
            continue
        total = _parse_int_like(raw.get("total"))
        pages = _parse_int_like(raw.get("pages"))
        page_length = _parse_int_like(raw.get("pageLength"))
        if total is not None and (pages is None or pages <= 0) and page_length:
            pages = max(1, math.ceil(total / max(1, page_length)))
        detail = _coerce_excel_text(raw.get("infoText", ""))
        source = _coerce_excel_text(raw.get("source", ""))
        if total is not None:
            logger.info(
                "[DataTableTotal] source=%s total=%s pages=%s page_length=%s info=%s",
                source,
                total,
                pages,
                page_length,
                detail[:250],
            )
            return total, pages, detail
    logger.warning("[DataTableTotal] Could not read UI total from DataTables API or DOM info.")
    return None, None, ""


async def _read_portal_menu_total(scope) -> tuple[Optional[int], str]:
    """Read the stable portal menu count for the active inbox when DataTables totals drift."""
    js = """
        () => {
            const parseLastNum = (text) => {
                const matches = String(text || '').match(/[0-9][0-9.,]*/g) || [];
                if (!matches.length) return null;
                const raw = matches[matches.length - 1].replace(/[.,]/g, '');
                const value = parseInt(raw, 10);
                return Number.isFinite(value) ? value : null;
            };
            const candidates = [
                { node: document.querySelector('a#m2766 .menu_count'), source: 'menu_count_exact' },
                { node: document.querySelector('a#m2766'), source: 'menu_anchor_exact' },
                { node: document.querySelector('#full_menu li.active a .menu_count'), source: 'menu_count_active' },
                { node: document.querySelector('#full_menu li.active a'), source: 'menu_anchor_active' },
                { node: document.querySelector('#menu_breadcrumb'), source: 'breadcrumb_only' },
            ];
            for (const item of candidates) {
                const node = item && item.node;
                if (!node) continue;
                const text = String(node.innerText || node.textContent || '').trim();
                const total = parseLastNum(text);
                if (Number.isFinite(total) && total >= 0) {
                    return { total, source: item.source, text };
                }
            }
            return { total: null, source: 'missing', text: '' };
        }
    """
    for candidate in _datatable_scope_targets(scope):
        try:
            raw = await candidate.evaluate(js)
        except Exception:
            continue
        if not isinstance(raw, dict):
            continue
        total = _parse_int_like(raw.get("total"))
        source = _coerce_excel_text(raw.get("source", ""))
        detail = _coerce_excel_text(raw.get("text", ""))
        if total is not None and total >= 0:
            logger.info(
                "[PortalMenuTotal] source=%s total=%s text=%s",
                source,
                total,
                detail[:200],
            )
            return total, source
    logger.warning("[PortalMenuTotal] Could not read active portal menu count.")
    return None, ""


async def _capture_table_diagnostics(page: Page, scope, label: str) -> None:
    """Write compact diagnostics when the portal table unexpectedly returns 0 rows."""
    try:
        script_dir, _, _ = _layout_dirs()
        diag_dir = os.path.join(script_dir, "logs", "diagnostics")
        os.makedirs(diag_dir, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_label = re.sub(r"[^A-Za-z0-9_.-]+", "_", str(label or "diag")).strip("_")
        png_path = os.path.join(diag_dir, f"{stamp}_{safe_label}.png")
        html_path = os.path.join(diag_dir, f"{stamp}_{safe_label}.html")
        table_info = await scope.evaluate("""() => {
                const rows = Array.from(document.querySelectorAll('#dt_basic tbody tr, table.dataTable tbody tr, table tbody tr'));
                const tables = Array.from(document.querySelectorAll('table'));
                const info = document.querySelector('#dt_basic_info, .dataTables_info');
                return {
                    url: location.href,
                    title: document.title,
                    tableCount: tables.length,
                    rowCount: rows.length,
                    infoText: info ? (info.innerText || info.textContent || '').trim() : '',
                    firstRows: rows.slice(0, 5).map(r => (r.innerText || r.textContent || '').trim()).filter(Boolean),
                    bodyText: (document.body ? (document.body.innerText || document.body.textContent || '') : '').slice(0, 1500)
                };
            }""")
        try:
            await page.screenshot(path=png_path, full_page=True)
        except Exception as exc:
            logger.warning("[Diag] Could not capture screenshot: %s", exc)
        try:
            html = await scope.content()
            with open(html_path, "w", encoding="utf-8") as fh:
                fh.write(html)
        except Exception as exc:
            logger.warning("[Diag] Could not capture html: %s", exc)
        logger.warning(
            "[Diag] table_empty label=%s url=%s title=%s tables=%s rows=%s info=%r firstRows=%r screenshot=%s html=%s",
            label,
            table_info.get("url"),
            table_info.get("title"),
            table_info.get("tableCount"),
            table_info.get("rowCount"),
            table_info.get("infoText"),
            table_info.get("firstRows"),
            png_path,
            html_path,
        )
    except Exception as exc:
        logger.warning("[Diag] table diagnostics failed: %s", exc)


async def _datatable_current_page(scope, table_sel: str = "#dt_basic") -> Optional[int]:
    js = """
        ([sel]) => {
            const table = document.querySelector(sel);
            const jq = window.jQuery || window.$;
            if (table && jq && jq.fn && jq.fn.dataTable) {
                try {
                    if (typeof jq.fn.dataTable.isDataTable === 'function' && !jq.fn.dataTable.isDataTable(table)) {
                        return null;
                    }
                    const dt = jq(table).DataTable();
                    if (dt && typeof dt.page === 'function') {
                        const info = typeof dt.page.info === 'function' ? dt.page.info() : null;
                        const bodyRows = table.querySelectorAll('tbody tr:not(.dataTables_empty)').length;
                        if (!(bodyRows > 0 && info && Number.isFinite(info.recordsDisplay) && info.recordsDisplay === 0)) {
                            const page = dt.page();
                            if (Number.isFinite(page)) return page + 1;
                        }
                    }
                } catch (e) {}
            }
            const active =
                document.querySelector('.dataTables_paginate .paginate_button.active') ||
                document.querySelector('.pagination .active') ||
                document.querySelector('li.active a');
            if (active) {
                const n = parseInt((active.innerText || active.textContent || '').trim(), 10);
                if (Number.isFinite(n) && n > 0) return n;
            }
            const info =
                document.querySelector(sel + '_info') ||
                document.querySelector('.dataTables_info');
            if (info) {
                const text = info.innerText || info.textContent || '';
                const m = text.match(/(\\d+)\\s*(?:-|Ä‘áº¿n|to)\\s*(\\d+)\\s*(?:\\/|cá»§a|of)\\s*(\\d+)/i);
                if (m) {
                    const end = parseInt(m[2], 10);
                    if (Number.isFinite(end) && end > 0) return Math.ceil(end / 10);
                }
            }
            return null;
        }
    """
    for candidate in _datatable_scope_targets(scope):
        try:
            value = await candidate.evaluate(js, [table_sel])
            page = _coerce_page_number(value)
            if page:
                return page
        except Exception:
            pass
    return None


async def _datatable_debug_snapshot(scope, table_sel: str = "#dt_basic") -> dict:
    """Read a compact snapshot for page-jump diagnostics."""
    js = """
        ([sel]) => {
            const table = document.querySelector(sel);
            const infoNode = document.querySelector(sel + '_info') || document.querySelector('.dataTables_info');
            const pagerNode = document.querySelector(sel + '_paginate') || document.querySelector('.dataTables_paginate');
            const rows = table ? table.querySelectorAll('tbody tr:not(.dataTables_empty)').length : 0;
            const out = {
                url: location.href,
                tableFound: !!table,
                tableId: table ? table.id : '',
                rowCount: rows,
                infoText: infoNode ? (infoNode.innerText || infoNode.textContent || '').trim() : '',
                pagerText: pagerNode ? (pagerNode.innerText || pagerNode.textContent || '').replace(/\\s+/g, ' ').trim() : ''
            };
            const jq = window.jQuery || window.$;
            if (table && jq && jq.fn && jq.fn.dataTable) {
                try {
                    out.isDataTable = typeof jq.fn.dataTable.isDataTable === 'function'
                        ? jq.fn.dataTable.isDataTable(table)
                        : true;
                    if (out.isDataTable) {
                        const dt = jq(table).DataTable();
                        const info = typeof dt.page.info === 'function' ? dt.page.info() : {};
                        out.apiPage = Number.isFinite(info.page) ? info.page + 1 : null;
                        out.apiPages = Number.isFinite(info.pages) ? info.pages : null;
                        out.apiLength = Number.isFinite(info.length) ? info.length : null;
                        out.recordsDisplay = Number.isFinite(info.recordsDisplay) ? info.recordsDisplay : null;
                        out.recordsTotal = Number.isFinite(info.recordsTotal) ? info.recordsTotal : null;
                        const settings = dt.settings && dt.settings()[0];
                        out.serverSide = !!(settings && settings.oFeatures && settings.oFeatures.bServerSide);
                    }
                } catch (e) {
                    out.apiError = String(e && e.message || e);
                }
            }
            return out;
        }
    """
    try:
        value = await scope.evaluate(js, [table_sel])
        return value if isinstance(value, dict) else {"raw": value}
    except Exception as exc:
        return {"error": str(exc)}


async def _set_datatable_page_length(
    scope, table_sel: str = "#dt_basic", page_length: int = 10
) -> bool:
    """Restore DataTable page length so scraped page numbers match download lookup."""
    global _DATATABLE_PAGE_HINT
    js = """
        ([sel, len]) => {
            const table = document.querySelector(sel);
            const jq = window.jQuery || window.$;
            if (!table || !jq || !jq.fn || !jq.fn.dataTable) return null;
            try {
                if (typeof jq.fn.dataTable.isDataTable === 'function' && !jq.fn.dataTable.isDataTable(table)) {
                    return {error: 'table_not_initialized'};
                }
                const dt = jq(table).DataTable();
                if (!dt || typeof dt.page !== 'function' || typeof dt.page.len !== 'function') return null;
                const before = typeof dt.page.info === 'function' ? dt.page.info() : {};
                const bodyRows = table.querySelectorAll('tbody tr:not(.dataTables_empty)').length;
                const display = Number.isFinite(before.recordsDisplay) ? before.recordsDisplay : null;
                if (bodyRows > 0 && (display === 0 || display === null)) {
                    return {error: 'datatable_api_inconsistent', before, bodyRows};
                }
                if (before && Number.isFinite(before.pages) && before.pages <= 1 && bodyRows > 0) {
                    return {error: 'datatable_pager_inconsistent', before, bodyRows};
                }
                dt.page.len(parseInt(len, 10) || 10).page(0).draw('page');
                const info = typeof dt.page.info === 'function' ? dt.page.info() : {};
                return {
                    page: Number.isFinite(info.page) ? info.page + 1 : null,
                    pages: Number.isFinite(info.pages) ? info.pages : null,
                    length: Number.isFinite(info.length) ? info.length : null,
                    recordsDisplay: Number.isFinite(info.recordsDisplay) ? info.recordsDisplay : null,
                    bodyRows
                };
            } catch (e) {
                return {error: String(e && e.message || e)};
            }
        }
    """
    for candidate in _datatable_scope_targets(scope):
        try:
            info = await candidate.evaluate(js, [table_sel, int(page_length)])
            if isinstance(info, dict) and not info.get("error"):
                await _datatable_processing_idle(scope, table_sel=table_sel, timeout=10000)
                _DATATABLE_PAGE_HINT = 1
                logger.info("[DataTableLen] restored length=%s info=%s", page_length, info)
                return True
            if info:
                logger.warning(
                    "[DataTableLen] could not restore length=%s info=%s", page_length, info
                )
        except Exception as exc:
            logger.warning("[DataTableLen] restore failed: %s", exc)
    return False


async def _datatable_force_reset_state(scope, table_sel: str = "#dt_basic") -> bool:
    """Force-reset DataTable filter/paging when API state is inconsistent with visible rows."""
    global _DATATABLE_PAGE_HINT
    js = """
        ([sel]) => {
            const table = document.querySelector(sel);
            const jq = window.jQuery || window.$;
            if (!table || !jq || !jq.fn || !jq.fn.dataTable) {
                return {ok: false, reason: 'jquery_datatable_missing'};
            }
            try {
                if (typeof jq.fn.dataTable.isDataTable === 'function' && !jq.fn.dataTable.isDataTable(table)) {
                    return {ok: false, reason: 'table_not_initialized'};
                }
                const dt = jq(table).DataTable();
                if (!dt) return {ok: false, reason: 'api_missing'};
                if (typeof dt.search === 'function') dt.search('');
                if (typeof dt.columns === 'function') {
                    try { dt.columns().search(''); } catch (e) {}
                }
                if (typeof dt.page === 'function') dt.page(0);
                if (typeof dt.draw === 'function') dt.draw('page');
                const info = typeof dt.page.info === 'function' ? dt.page.info() : {};
                const bodyRows = table.querySelectorAll('tbody tr:not(.dataTables_empty)').length;
                return {
                    ok: true,
                    page: Number.isFinite(info.page) ? info.page + 1 : null,
                    pages: Number.isFinite(info.pages) ? info.pages : null,
                    recordsDisplay: Number.isFinite(info.recordsDisplay) ? info.recordsDisplay : null,
                    recordsTotal: Number.isFinite(info.recordsTotal) ? info.recordsTotal : null,
                    bodyRows
                };
            } catch (e) {
                return {ok: false, reason: String(e && e.message || e)};
            }
        }
    """
    for candidate in _datatable_scope_targets(scope):
        try:
            result = await candidate.evaluate(js, [table_sel])
            if isinstance(result, dict) and result.get("ok"):
                await _datatable_processing_idle(scope, table_sel=table_sel, timeout=10000)
                _DATATABLE_PAGE_HINT = 1
                logger.info("[DataTableReset] recovered datatable state: %s", result)
                return True
            logger.warning("[DataTableReset] failed to recover datatable state: %s", result)
        except Exception as exc:
            logger.warning("[DataTableReset] evaluate failed: %s", exc)
    return False


async def _click_datatable_pager(scope, direction: str, table_sel: str = "#dt_basic") -> bool:
    if direction == "next":
        selectors = (
            "#dt_basic_next:not(.disabled) a",
            "#dt_basic_next:not(.disabled)",
            "li.next:not(.disabled) a",
            ".pagination li.next:not(.disabled) a",
            "a.paginate_button.next:not(.disabled)",
            "a:has(i.fa-forward):not(.disabled)",
            "a:has(i.fa-chevron-right):not(.disabled)",
            "a[title*='Tiáº¿p']:not(.disabled)",
            ".paginate_button.next:not(.disabled) a",
            ".dataTables_paginate .next:not(.disabled)",
        )
    else:
        selectors = (
            "#dt_basic_previous:not(.disabled) a",
            "#dt_basic_previous:not(.disabled)",
            "li.previous:not(.disabled) a",
            ".pagination li.previous:not(.disabled) a",
            "a.paginate_button.previous:not(.disabled)",
            "a:has(i.fa-backward):not(.disabled)",
            "a:has(i.fa-chevron-left):not(.disabled)",
            "a[title*='TrÆ°á»›c']:not(.disabled)",
            "a[title*='Trá»Ÿ']:not(.disabled)",
            ".paginate_button.previous:not(.disabled) a",
            ".dataTables_paginate .previous:not(.disabled)",
        )

    for candidate in _datatable_scope_targets(scope):
        for selector in selectors:
            try:
                btn = candidate.locator(selector).first
                if await btn.count() <= 0:
                    continue
                disabled = False
                try:
                    disabled = await btn.evaluate(
                        "n => n.classList.contains('disabled') || "
                        "n.closest('.disabled') !== null || n.style.display === 'none'"
                    )
                except Exception:
                    disabled = False
                if disabled:
                    continue
                await btn.evaluate("n => n.click()")
                await _datatable_processing_idle(scope, table_sel=table_sel, timeout=8000)
                return True
            except Exception:
                continue
        try:
            js_result = await candidate.evaluate(
                """
                ([sel, dir]) => {
                    const roots = [
                        document.querySelector(sel + '_paginate'),
                        document.querySelector(sel + '_wrapper .dataTables_paginate'),
                        document.querySelector('.dataTables_paginate'),
                        document.querySelector('.pagination'),
                    ].filter(Boolean);
                    const disabled = (node) => {
                        if (!node) return true;
                        const style = window.getComputedStyle ? window.getComputedStyle(node) : null;
                        if (style && (style.display === 'none' || style.visibility === 'hidden')) return true;
                        return node.classList.contains('disabled')
                            || node.getAttribute('aria-disabled') === 'true'
                            || node.closest('.disabled,[aria-disabled=\"true\"]') !== null;
                    };
                    const tokens = dir === 'next'
                        ? ['next', 'tiếp', 'tiep', 'sau', 'forward', 'chevron-right', 'angle-right']
                        : ['previous', 'prev', 'trước', 'truoc', 'lùi', 'lui', 'back', 'chevron-left', 'angle-left'];
                    for (const root of roots) {
                        const nodes = root.querySelectorAll('a,button,span,li,div');
                        for (const node of nodes) {
                            const blob = [
                                node.innerText || node.textContent || '',
                                node.className || '',
                                node.getAttribute && node.getAttribute('title') || '',
                                node.getAttribute && node.getAttribute('aria-label') || '',
                            ].join(' ').toLowerCase();
                            if (!blob || !tokens.some(tok => blob.includes(tok))) continue;
                            const clickable = node.matches('a,button') ? node : (node.querySelector('a,button') || node);
                            if (disabled(node) || disabled(clickable)) continue;
                            clickable.click();
                            return {
                                ok: true,
                                tag: clickable.tagName,
                                text: (clickable.innerText || clickable.textContent || '').trim(),
                                className: clickable.className || '',
                            };
                        }
                    }
                    return {ok: false, reason: 'no_direction_button'};
                }
                """,
                [table_sel, direction],
            )
            if isinstance(js_result, dict) and js_result.get("ok"):
                logger.info("[PageJump] JS pager click %s via %s", direction, js_result)
                await _datatable_processing_idle(scope, table_sel=table_sel, timeout=8000)
                return True
        except Exception:
            pass
    return False


async def _click_datatable_page_number(scope, page_num: int, table_sel: str = "#dt_basic") -> bool:
    """Click a visible numeric pager button when next/previous is unreliable."""
    if not page_num or page_num < 1:
        return False
    selectors = (
        f"#dt_basic_paginate a:has-text('{page_num}')",
        f"#dt_basic_paginate li:not(.disabled) a:has-text('{page_num}')",
        f".dataTables_paginate a:has-text('{page_num}')",
        f".pagination li:not(.disabled) a:has-text('{page_num}')",
        f"a.paginate_button:has-text('{page_num}')",
    )
    for candidate in _datatable_scope_targets(scope):
        for selector in selectors:
            try:
                loc = candidate.locator(selector)
                count = await loc.count()
                for idx in range(count):
                    btn = loc.nth(idx)
                    text = (await btn.inner_text(timeout=700)).strip()
                    if text != str(page_num):
                        continue
                    disabled = await btn.evaluate(
                        "n => n.classList.contains('disabled') || "
                        "n.closest('.disabled') !== null || n.style.display === 'none'"
                    )
                    if disabled:
                        continue
                    await btn.evaluate("n => n.click()")
                    await _datatable_processing_idle(scope, table_sel=table_sel, timeout=8000)
                    return True
            except Exception:
                continue
    return False


async def _goto_datatable_page(scope, table_sel: str, page_num: int) -> bool:
    """Try to jump the DataTable to a 1-based page number."""
    global _DATATABLE_PAGE_HINT
    if not page_num or page_num < 1:
        return False
    if _DATATABLE_PAGE_HINT == page_num:
        confirmed_page = await _datatable_current_page(scope, table_sel=table_sel)
        if confirmed_page == page_num:
            logger.info(
                f"[PageJump] Already on DataTable page {page_num} by verified runtime hint."
            )
            return True
        logger.info(
            f"[PageJump] Runtime hint was stale ({_DATATABLE_PAGE_HINT}); "
            f"detected={confirmed_page}; target={page_num}."
        )

    js = """
        ([sel, targetPage]) => {
            const pageIndex = parseInt(targetPage, 10) - 1;
            if (!Number.isFinite(pageIndex) || pageIndex < 0) return {ok: false, reason: 'bad_target'};
            const table = document.querySelector(sel);
            if (!table) return {ok: false, reason: 'table_missing'};
            const jq = window.jQuery || window.$;
            if (jq && jq.fn && jq.fn.dataTable) {
                try {
                    if (typeof jq.fn.dataTable.isDataTable === 'function' && !jq.fn.dataTable.isDataTable(table)) {
                        return {ok: false, reason: 'table_not_initialized'};
                    }
                    const dt = jq(table).DataTable();
                    if (!dt) return {ok: false, reason: 'api_missing'};
                    if (typeof dt.page === 'function') {
                        const info = typeof dt.page.info === 'function' ? dt.page.info() : null;
                        const bodyRows = table.querySelectorAll('tbody tr:not(.dataTables_empty)').length;
                        if (bodyRows > 0 && info && Number.isFinite(info.recordsDisplay) && info.recordsDisplay === 0) {
                            return {ok: false, reason: 'datatable_api_inconsistent', info, bodyRows};
                        }
                        if (info && Number.isFinite(info.pages) && info.pages <= 1) {
                            return {ok: false, reason: 'single_page', info, bodyRows};
                        }
                        if (info && Number.isFinite(info.pages) && pageIndex >= info.pages) {
                            return {ok: false, reason: 'target_out_of_range', info, bodyRows};
                        }
                        dt.page(pageIndex).draw('page');
                        const after = typeof dt.page.info === 'function' ? dt.page.info() : null;
                        return {ok: true, before: info, after};
                    }
                } catch (e) {
                    return {ok: false, reason: String(e && e.message || e)};
                }
            }
            return {ok: false, reason: 'jquery_datatable_missing'};
        }
    """

    reset_attempted = False
    for candidate in _datatable_scope_targets(scope):
        try:
            result = await candidate.evaluate(js, [table_sel, str(page_num)])
            ok = bool(result.get("ok")) if isinstance(result, dict) else bool(result)
            if ok:
                await _datatable_processing_idle(scope, table_sel=table_sel, timeout=8000)
                confirmed_page = await _datatable_current_page(scope, table_sel=table_sel)
                if confirmed_page == page_num:
                    _DATATABLE_PAGE_HINT = page_num
                    logger.info(
                        "[PageJump] DataTable API jumped to page %s; result=%s", page_num, result
                    )
                    return True
                logger.warning(
                    f"[PageJump] DataTable API draw did not confirm target page; "
                    f"detected={confirmed_page}; target={page_num}; result={result}."
                )
            else:
                logger.warning(
                    "[PageJump] DataTable API refused target=%s; result=%s", page_num, result
                )
                reason = result.get("reason") if isinstance(result, dict) else ""
                if not reset_attempted and reason in (
                    "datatable_api_inconsistent",
                    "table_not_initialized",
                    "single_page",
                ):
                    reset_attempted = True
                    if await _datatable_force_reset_state(scope, table_sel=table_sel):
                        logger.info("[PageJump] Retrying DataTable API jump after force reset.")
                        try:
                            retried = await candidate.evaluate(js, [table_sel, str(page_num)])
                        except Exception:
                            retried = None
                        retry_ok = (
                            bool(retried.get("ok")) if isinstance(retried, dict) else bool(retried)
                        )
                        if retry_ok:
                            await _datatable_processing_idle(
                                scope, table_sel=table_sel, timeout=8000
                            )
                            confirmed_page = await _datatable_current_page(
                                scope, table_sel=table_sel
                            )
                            if confirmed_page == page_num:
                                _DATATABLE_PAGE_HINT = page_num
                                logger.info(
                                    "[PageJump] DataTable API jump succeeded after reset; result=%s",
                                    retried,
                                )
                                return True
                            logger.warning(
                                "[PageJump] Retry draw did not confirm target page; detected=%s; target=%s; result=%s",
                                confirmed_page,
                                page_num,
                                retried,
                            )
        except Exception:
            pass

    current_page = (
        await _datatable_current_page(scope, table_sel=table_sel) or _DATATABLE_PAGE_HINT
    )
    if current_page == page_num:
        _DATATABLE_PAGE_HINT = page_num
        logger.info(f"[PageJump] Confirmed DataTable page {page_num}.")
        return True
    if not current_page:
        snapshot = await _datatable_debug_snapshot(scope, table_sel=table_sel)
        logger.warning(
            f"[PageJump] Cannot detect current page before target={page_num}; snapshot={snapshot}."
        )
        return False

    if await _click_datatable_page_number(scope, page_num, table_sel=table_sel):
        confirmed_page = await _datatable_current_page(scope, table_sel=table_sel)
        if confirmed_page == page_num:
            _DATATABLE_PAGE_HINT = page_num
            logger.info(f"[PageJump] Numeric pager clicked page {page_num}.")
            return True
        logger.warning(
            f"[PageJump] Numeric pager click did not confirm target; "
            f"detected={confirmed_page}; target={page_num}."
        )
        logger.warning(
            "[PageJumpDiag] snapshot=%s",
            await _datatable_debug_snapshot(scope, table_sel=table_sel),
        )

    direction = "next" if current_page < page_num else "previous"
    steps = abs(page_num - current_page)
    logger.info(f"[PageJump] Walking {direction} {steps} step(s): {current_page} -> {page_num}.")
    for _ in range(steps):
        if not await _click_datatable_pager(scope, direction, table_sel=table_sel):
            logger.warning(
                f"[PageJump] Could not click {direction}; current_hint={current_page}; target={page_num}."
            )
            logger.warning(
                "[PageJumpDiag] snapshot=%s",
                await _datatable_debug_snapshot(scope, table_sel=table_sel),
            )
            return False
        current_page = current_page + 1 if direction == "next" else current_page - 1
        _DATATABLE_PAGE_HINT = current_page
    confirmed_page = await _datatable_current_page(scope, table_sel=table_sel)
    if confirmed_page == page_num:
        _DATATABLE_PAGE_HINT = page_num
        return True
    logger.warning(
        f"[PageJump] Walk ended on wrong page; detected={confirmed_page}; "
        f"hint={_DATATABLE_PAGE_HINT}; target={page_num}."
    )
    logger.warning(
        "[PageJumpDiag] snapshot=%s", await _datatable_debug_snapshot(scope, table_sel=table_sel)
    )
    return False


def _download_signature(row: dict) -> str:
    """ChÃ¡Â»Â¯ kÃƒÂ½ Ã¡Â»â€¢n Ã„â€˜Ã¡Â»â€¹nh Ã„â€˜Ã¡Â»Æ’ nhÃ¡ÂºÂ­n diÃ¡Â»â€¡n Ã„â€˜ÃƒÂºng 1 vÃ„Æ’n bÃ¡ÂºÂ£n."""
    return "|".join(
        [
            _normalize(str(row.get("so_den", ""))),
            _normalize(str(infer_document_form_from_record(row) or row.get("hinh_thuc_col", ""))),
            _normalize(str(row.get("so_ky_hieu_col", ""))),
            _normalize(str(row.get("trich_yeu_col", ""))),
            _normalize(str(row.get("don_vi_ban_hanh_col", ""))),
        ]
    )


def _download_restore_key(row: dict) -> str:
    """
    KhÃƒÂ³a phÃ¡Â»Â¥c hÃ¡Â»â€œi khÃƒÂ´ng phÃ¡Â»Â¥ thuÃ¡Â»â„¢c cÃ†Â¡ quan ban hÃƒÂ nh.

    DÃƒÂ¹ng khi file bÃ¡Â»â€¹ quarantine trÃ†Â°Ã¡Â»â€ºc Ã„â€˜ÃƒÂ³ nhÃ†Â°ng lÃ¡ÂºÂ§n chÃ¡ÂºÂ¡y sau mÃ¡Â»â€ºi xÃƒÂ¡c Ã„â€˜Ã¡Â»â€¹nh Ã„â€˜Ã†Â°Ã¡Â»Â£c
    `CÃ†Â¡ quan ban hÃƒÂ nh`. Khi Ã„â€˜ÃƒÂ³ file vÃ¡ÂºÂ«n Ã„â€˜Ã†Â°Ã¡Â»Â£c match Ã„â€˜ÃƒÂºng vÃƒÂ  trÃ¡ÂºÂ£ vÃ¡Â»Â folder chuÃ¡ÂºÂ©n.
    """
    return "|".join(
        [
            _normalize(str(row.get("so_den", ""))),
            _normalize(str(infer_document_form_from_record(row) or row.get("hinh_thuc_col", ""))),
            _normalize(str(row.get("so_ky_hieu_col", ""))),
            _normalize(str(row.get("trich_yeu_col", ""))),
        ]
    )


def _extract_path_from_excel_value(raw_value: object) -> str:
    text = _coerce_excel_text(raw_value)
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


def _is_path_within_root(path: str, root: str) -> bool:
    try:
        path_abs = os.path.abspath(path)
        root_abs = os.path.abspath(root)
        return path_abs == root_abs or path_abs.startswith(root_abs + os.sep)
    except Exception:
        return False


def _prune_empty_parent_dirs(path: str, stop_dir: str) -> None:
    current = os.path.abspath(path)
    stop_abs = os.path.abspath(stop_dir)
    while current and current != stop_abs:
        try:
            if not os.path.isdir(current) or os.listdir(current):
                break
            os.rmdir(current)
        except Exception:
            break
        current = os.path.dirname(current)


def _purge_previous_download_artifacts(
    row: dict,
    final_dir: str,
    year_tag: str,
    document_folder: str,
) -> list[str]:
    root_abs = os.path.abspath(final_dir)
    year_root = os.path.join(root_abs, year_tag)
    meta = _parse_bot_metadata(row.get("Bot_Metadata", "{}"))
    folder_candidates: list[str] = []

    def _add_folder(path: str) -> None:
        if not path:
            return
        folder = os.path.abspath(path)
        if folder == root_abs:
            return
        if not _is_path_within_root(folder, root_abs):
            return
        if folder not in folder_candidates:
            folder_candidates.append(folder)

    for raw_path in (
        row.get("download_path", row.get("ÄÆ°á»ng dáº«n file lÆ°u", "")),
        row.get("bundle_download_path", ""),
        meta.get("file_path", ""),
        meta.get("bundle_file_path", ""),
    ):
        path = _extract_path_from_excel_value(raw_path)
        if not path:
            continue
        if os.path.isdir(path):
            _add_folder(path)
        else:
            _add_folder(os.path.dirname(path))

    if document_folder:
        _add_folder(document_folder)

    if os.path.isdir(year_root):
        for key in ("saved_filename", "bundle_saved_filename"):
            saved_name = _coerce_excel_text(meta.get(key, ""))
            if not saved_name:
                continue
            if document_folder:
                candidate = os.path.join(document_folder, saved_name)
                if os.path.exists(candidate):
                    if os.path.isdir(candidate):
                        _add_folder(candidate)
                    else:
                        _add_folder(os.path.dirname(candidate))
            for match in glob.glob(os.path.join(year_root, "**", saved_name), recursive=True):
                if os.path.isdir(match):
                    _add_folder(match)
                else:
                    _add_folder(os.path.dirname(match))

    deleted: list[str] = []
    for folder in sorted(folder_candidates, key=len, reverse=True):
        if not os.path.exists(folder):
            continue
        if not _is_path_within_root(folder, root_abs):
            continue
        try:
            shutil.rmtree(folder)
            deleted.append(folder)
            _prune_empty_parent_dirs(os.path.dirname(folder), root_abs)
        except Exception as exc:
            logger.warning("[DeleteData] Could not remove %s: %s", folder, exc)
    return deleted


async def _count_popup_file_candidates(scope, download_strategy: str = "legacy") -> int:
    """Ã„ÂÃ¡ÂºÂ¿m sÃ¡Â»â€˜ file/Ã„â€˜ÃƒÂ­nh kÃƒÂ¨m cÃƒÂ³ thÃ¡Â»Æ’ tÃ¡ÂºÂ£i trong popup Ã„â€˜Ã¡Â»Æ’ chÃ¡Â»Ân chiÃ¡ÂºÂ¿n lÃ†Â°Ã¡Â»Â£c phÃƒÂ¹ hÃ¡Â»Â£p."""
    js = """
        (strategy) => {
            const nodes = Array.from(document.querySelectorAll('a, button, [role="link"]'));
            const seen = new Set();
            let count = 0;
            for (const el of nodes) {
                if (!el) continue;
                if (el.offsetParent === null && el.getAttribute('aria-hidden') !== 'false') continue;
                const text = (el.innerText || el.textContent || '').trim();
                const title = (el.getAttribute('title') || '').trim();
                const href = (el.getAttribute('href') || '').trim();
                const onclick = (el.getAttribute('onclick') || '').trim();
                const cls = (el.getAttribute('class') || '').trim();
                const data = Array.from(el.attributes || [])
                    .filter((attr) => attr.name && attr.name.toLowerCase().startsWith('data-'))
                    .map((attr) => attr.value || '')
                    .join(' ');
                const blob = `${text} ${title} ${href} ${onclick} ${cls} ${data}`.toLowerCase();
                const legacyHit = blob.includes('.pdf') || blob.includes('.doc') || blob.includes('.docx')
                    || blob.includes('.xls') || blob.includes('.xlsx') || blob.includes('scan_');
                const newPortalHit = strategy === 'new_portal'
                    && /(download|getfile|filedownload|tai|dinh kem|Ä‘Ã­nh kÃ¨m|tep|tá»‡p|attachment|paperclip|fa-download|glyphicon-download)/i.test(blob);
                if (!legacyHit && !newPortalHit) {
                    continue;
                }
                const key = href || onclick || title || text;
                if (!key || seen.has(key)) continue;
                seen.add(key);
                count += 1;
            }
            return count;
        }
    """
    try:
        return int(await scope.evaluate(js, download_strategy))
    except Exception:
        return 0


_DOWNLOAD_FAST_SELECTORS = (
    "#download",
    "button#download",
    "#secondaryDownload",
    "[title='Download']",
    "[aria-label='Download']",
    "a[href*='download']",
    "a[href$='.pdf']",
    "a[href*='.pdf']",
    "a[href$='.doc']",
    "a[href*='.doc']",
    "a[href$='.docx']",
    "a[href*='.docx']",
    "a[href$='.xls']",
    "a[href*='.xls']",
    "a[href$='.xlsx']",
    "a[href*='.xlsx']",
    "a[href$='.zip']",
    "a[href$='.rar']",
)

_NEW_PORTAL_DOWNLOAD_SELECTORS = (
    "[onclick*='download' i]",
    "[onclick*='Download' i]",
    "[onclick*='File' i]",
    "[onclick*='file' i]",
    "[onclick*='Tai' i]",
    "[onclick*='tai' i]",
    "[href*='download' i]",
    "[href*='Download' i]",
    "[href*='GetFile' i]",
    "[href*='FileDownload' i]",
    "[data-url*='download' i]",
    "[data-href*='download' i]",
    "[data-file*='download' i]",
    "[class*='download' i]",
    "[class*='fa-download' i]",
    "[class*='glyphicon-download' i]",
    "[class*='paperclip' i]",
    "[class*='attachment' i]",
    "a:has-text('Táº£i')",
    "button:has-text('Táº£i')",
    "span:has-text('Táº£i')",
    "a:has-text('Download')",
    "button:has-text('Download')",
    "a:has-text('ÄÃ­nh kÃ¨m')",
    "button:has-text('ÄÃ­nh kÃ¨m')",
    "a:has-text('Dinh kem')",
    "button:has-text('Dinh kem')",
    "a:has-text('File')",
    "button:has-text('File')",
)

_NEW_PORTAL_ATTACHMENT_OPENERS = (
    "a:has-text('ÄÃ­nh kÃ¨m')",
    "button:has-text('ÄÃ­nh kÃ¨m')",
    "[role='tab']:has-text('ÄÃ­nh kÃ¨m')",
    "a:has-text('Dinh kem')",
    "button:has-text('Dinh kem')",
    "[role='tab']:has-text('Dinh kem')",
    "a:has-text('Tá»‡p')",
    "button:has-text('Tá»‡p')",
    "[role='tab']:has-text('Tá»‡p')",
    "a:has-text('File')",
    "button:has-text('File')",
    "[role='tab']:has-text('File')",
    "a:has-text('VÄƒn báº£n Ä‘Ã­nh kÃ¨m')",
    "button:has-text('VÄƒn báº£n Ä‘Ã­nh kÃ¨m')",
    "a:has-text('Ho so')",
    "button:has-text('Ho so')",
)

_NEW_PORTAL_ATTACHMENT_GROUP_MARKERS = (
    "tailieupdf",
    "tailieuword",
    "tailieuexcel",
    "hinhanhdinhkem",
    "teptinkhac",
)
_NEW_PORTAL_ATTACHMENT_FILENAME_RE = re.compile(
    r"([^\s<>:\"'|?*]+\.(?:pdf|doc|docx|xls|xlsx|ppt|pptx|zip|rar|7z|jpg|jpeg|png))",
    flags=re.I,
)
_NEW_PORTAL_ATTACHMENT_DOWNLOAD_CALL_RE = re.compile(
    r"\b(?:downloadFileAttach|filedownload|filedownloadCheckRole)\s*\(\s*(['\"])(.*?)\1\s*,\s*(['\"])(.*?)\3",
    flags=re.I,
)


def _attachment_kind_from_ext(ext: str) -> str:
    ext = str(ext or "").strip().lower()
    if ext == ".pdf":
        return "pdf"
    if ext in {".doc", ".docx"}:
        return "word"
    return "other"


def _portal_download_scopes(popup_scope, actual_page: Page) -> list[tuple[str, object]]:
    scopes: list[tuple[str, object]] = []
    seen: set[int] = set()
    for scope_name, scope in [("popup", popup_scope), ("page", actual_page)] + [
        (f"frame_{idx}", frame)
        for idx, frame in enumerate(getattr(actual_page, "frames", []) or [])
    ]:
        if scope is None or id(scope) in seen:
            continue
        scopes.append((scope_name, scope))
        seen.add(id(scope))
    return scopes


def _extract_attachment_filename(*parts: object) -> str:
    for part in parts:
        text = str(part or "").strip()
        if not text:
            continue
        match = _NEW_PORTAL_ATTACHMENT_FILENAME_RE.search(text)
        if match:
            return os.path.basename(match.group(1).strip().strip("()[]{}<>.,;:"))
    return ""


def _extract_new_portal_download_call(onclick: str) -> tuple[str, str]:
    """Return (file_path, filename) from NEW PORTAL filedownload/downloadFileAttach calls."""
    match = _NEW_PORTAL_ATTACHMENT_DOWNLOAD_CALL_RE.search(str(onclick or ""))
    if not match:
        return "", ""
    return str(match.group(2) or "").strip(), unquote(str(match.group(4) or "").strip())


_NEW_PORTAL_WEAK_FILENAME_TOKENS = {
    "attachment",
    "ban",
    "document",
    "download",
    "file",
    "img",
    "image",
    "pdf",
    "scan",
    "scanned",
    "signed",
    "tailieu",
    "tai",
    "tep",
    "upload",
    "vanban",
    "vb",
    "word",
    "excel",
}
_NEW_PORTAL_FAMILY_TOKEN_RE = re.compile(r"\b(?:tcs\d{1,2}|ckkv\d{1,2}|kv\d{1,2}|thads|sct|ubnd)\b", re.I)


def _new_portal_symbol_head(raw_value: object) -> str:
    text = _coerce_excel_text(raw_value).strip()
    match = re.search(r"(\d{2,6})", text)
    return match.group(1) if match else ""


def _new_portal_symbol_tokens(raw_value: object) -> set[str]:
    soft = _normalize_soft_compare(raw_value)
    if not soft:
        return set()
    return {
        token
        for token in re.findall(r"[a-z]+[0-9]*", soft)
        if token and token not in _NEW_PORTAL_WEAK_FILENAME_TOKENS
    }


def _new_portal_family_tokens(raw_value: object) -> set[str]:
    soft = _normalize_soft_compare(raw_value)
    if not soft:
        return set()
    return {token.lower() for token in _NEW_PORTAL_FAMILY_TOKEN_RE.findall(soft)}


def _new_portal_row_identity(row: Optional[dict]) -> dict:
    if not isinstance(row, dict):
        return {
            "symbol_raw": "",
            "symbol_compact": "",
            "symbol_soft": "",
            "symbol_head": "",
            "symbol_tokens": set(),
            "family_tokens": set(),
            "so_den_raw": "",
            "so_den_soft": "",
            "agency_raw": "",
            "agency_soft": "",
        }
    symbol_raw = _coerce_excel_text(row.get("so_ky_hieu_col", row.get("symbol", ""))).strip()
    so_den_raw = _coerce_excel_text(row.get("so_den", "")).strip()
    agency_raw = _coerce_excel_text(row.get("don_vi_ban_hanh_col", row.get("agency", ""))).strip()
    return {
        "symbol_raw": symbol_raw,
        "symbol_compact": _normalize(symbol_raw),
        "symbol_soft": _normalize_soft_compare(symbol_raw),
        "symbol_head": _new_portal_symbol_head(symbol_raw),
        "symbol_tokens": _new_portal_symbol_tokens(symbol_raw),
        "family_tokens": _new_portal_family_tokens(symbol_raw),
        "so_den_raw": so_den_raw,
        "so_den_soft": _normalize_soft_compare(so_den_raw),
        "agency_raw": agency_raw,
        "agency_soft": _normalize_soft_compare(agency_raw),
    }


def _new_portal_candidate_symbol_hint(candidate: dict) -> dict:
    file_name = (
        candidate.get("filename_hint")
        or candidate.get("download_name")
        or candidate.get("text")
        or ""
    )
    stem = os.path.splitext(str(file_name or "").strip())[0]
    soft = _normalize_soft_compare(stem)
    compact = _normalize(stem)
    head = _new_portal_symbol_head(stem)
    tokens = {
        token
        for token in re.findall(r"[a-z]+[0-9]*", soft)
        if token and token not in _NEW_PORTAL_WEAK_FILENAME_TOKENS
    }
    families = {token.lower() for token in _NEW_PORTAL_FAMILY_TOKEN_RE.findall(soft)}
    return {
        "raw": stem,
        "soft": soft,
        "compact": compact,
        "head": head,
        "tokens": tokens,
        "families": families,
    }


def _new_portal_candidate_conflict_reason(candidate: dict, identity: dict) -> str:
    hint = _new_portal_candidate_symbol_hint(candidate)
    expected_compact = str(identity.get("symbol_compact", "") or "")
    expected_head = str(identity.get("symbol_head", "") or "")
    expected_tokens = set(identity.get("symbol_tokens", set()) or set())
    expected_families = set(identity.get("family_tokens", set()) or set())
    candidate_name = candidate.get("filename_hint") or candidate.get("download_name") or ""

    if expected_compact and hint["compact"] and expected_compact in hint["compact"]:
        return ""

    if expected_families and hint["families"] and hint["families"].isdisjoint(expected_families):
        return (
            f"family_mismatch candidate={sorted(hint['families'])} "
            f"expected={sorted(expected_families)} file={candidate_name}"
        )

    if hint["head"] and expected_head and hint["head"] != expected_head:
        if hint["tokens"] and hint["tokens"].isdisjoint(expected_tokens):
            return (
                f"symbol_hint_mismatch candidate={hint['head']}:{'/'.join(sorted(hint['tokens']))} "
                f"expected={expected_head}:{'/'.join(sorted(expected_tokens))} file={candidate_name}"
            )

    return ""


def _score_new_portal_candidate_root(candidate: dict) -> int:
    score = 0
    if candidate.get("root_symbol_hit"):
        score += 24
    if candidate.get("root_so_den_hit"):
        score += 18
    if candidate.get("root_agency_hit"):
        score += 8
    if candidate.get("root_bucket_id"):
        score += 8
    if candidate.get("root_visible"):
        score += 6
    if str(candidate.get("root_tag", "") or "").lower() not in {"", "body", "html"}:
        score += 3
    if candidate.get("scope_name") == "popup":
        score += 2
    if candidate.get("root_list_shell"):
        score -= 24
    return score


def _filter_new_portal_attachment_candidates_for_row(
    candidates: list[dict],
    *,
    row: Optional[dict],
) -> tuple[list[dict], dict]:
    identity = _new_portal_row_identity(row)
    meta = _parse_bot_metadata(row.get("Bot_Metadata", "{}")) if isinstance(row, dict) else {}
    popup_status = str(meta.get("popup_guard_status", "") or "").strip().lower()
    popup_message = str(meta.get("popup_guard_message", "") or "").strip().lower()
    popup_list_shell = (
        "exact_row" in popup_status
        or "sparse_popup" in popup_status
        or "list shell" in popup_message
    )

    grouped: dict[str, dict] = {}
    for item in candidates:
        root_key = str(item.get("root_key", "") or f"{item.get('scope_name', '')}|body")
        item["root_key"] = root_key
        entry = grouped.setdefault(
            root_key,
            {
                "key": root_key,
                "score": -999,
                "count": 0,
                "symbol_hit": False,
                "so_den_hit": False,
                "agency_hit": False,
                "list_shell": False,
                "visible": False,
                "bucket_id": "",
                "text_preview": str(item.get("root_text_preview", "") or ""),
            },
        )
        entry["count"] += 1
        entry["score"] = max(entry["score"], _score_new_portal_candidate_root(item))
        entry["symbol_hit"] = bool(entry["symbol_hit"] or item.get("root_symbol_hit"))
        entry["so_den_hit"] = bool(entry["so_den_hit"] or item.get("root_so_den_hit"))
        entry["agency_hit"] = bool(entry["agency_hit"] or item.get("root_agency_hit"))
        entry["list_shell"] = bool(entry["list_shell"] or item.get("root_list_shell"))
        entry["visible"] = bool(entry["visible"] or item.get("root_visible"))
        if not entry["bucket_id"]:
            entry["bucket_id"] = str(item.get("root_bucket_id", "") or "")

    ordered_roots = sorted(
        grouped.values(),
        key=lambda entry: (
            -int(entry["score"]),
            -int(bool(entry["symbol_hit"])),
            -int(bool(entry["so_den_hit"])),
            -int(bool(entry["bucket_id"])),
            -int(entry["count"]),
            entry["key"],
        ),
    )
    best_root = ordered_roots[0] if ordered_roots else None
    if best_root and len(ordered_roots) > 1:
        selected_pool = [item for item in candidates if item.get("root_key") == best_root["key"]]
    else:
        selected_pool = list(candidates)

    weak_context = bool(
        popup_list_shell
        and best_root
        and best_root.get("list_shell")
        and not (best_root.get("symbol_hit") or best_root.get("so_den_hit"))
    )

    kept: list[dict] = []
    rejected: list[dict] = []
    for item in selected_pool:
        conflict_reason = _new_portal_candidate_conflict_reason(item, identity)
        if conflict_reason:
            item = dict(item)
            item["guard_reject_reason"] = conflict_reason
            rejected.append(item)
            continue
        if weak_context:
            item = dict(item)
            item["guard_reject_reason"] = "weak_list_shell_context_without_identity_root"
            rejected.append(item)
            continue
        kept.append(item)

    return kept, {
        "popup_list_shell": popup_list_shell,
        "weak_context": weak_context,
        "selected_root": best_root or {},
        "root_candidates": ordered_roots,
        "selected_count": len(selected_pool),
        "kept_count": len(kept),
        "rejected_count": len(rejected),
        "rejected_reasons": [str(item.get("guard_reject_reason", "") or "") for item in rejected[:8]],
        "selected_names": [str(item.get("filename_hint", "") or "") for item in kept[:8]],
        "rejected_names": [str(item.get("filename_hint", "") or "") for item in rejected[:8]],
    }


def _attachment_target_base(target_base: str, candidate: dict, index: int) -> str:
    if index <= 1:
        return target_base
    stem = os.path.splitext(candidate.get("filename_hint", "") or "")[0]
    name_piece = _short_name_piece(stem, max_words=6, max_len=42)
    return _compose_name(target_base, f"{index:02d}", name_piece or "attachment", max_len=140)


def _merge_row_bot_metadata(row: Optional[dict], **updates) -> None:
    if not isinstance(row, dict):
        return
    meta = _parse_bot_metadata(row.get("Bot_Metadata", "{}"))
    for key, value in updates.items():
        if value is None:
            continue
        meta[key] = value
    row["Bot_Metadata"] = json.dumps(meta, ensure_ascii=False)


def _normalize_soft_compare(raw: str) -> str:
    """Accent-insensitive text normalization while preserving token boundaries."""
    if not raw:
        return ""
    s = str(raw).strip().lower()
    marker_score = sum(s.count(m) for m in ("Ã", "Â", "Ä", "á»", "â"))
    if marker_score > 0:
        for enc in ("latin1", "cp1252"):
            try:
                repaired = s.encode(enc, errors="strict").decode("utf-8", errors="strict")
            except Exception:
                continue
            repaired_score = sum(repaired.count(m) for m in ("Ã", "Â", "Ä", "á»", "â"))
            if repaired and repaired_score < marker_score:
                s = repaired
                marker_score = repaired_score
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"[\u2013\u2014\u2212\u2010\u2011]", "-", s)
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _soft_phrase_hit(needle: str, haystack_soft: str) -> bool:
    soft = _normalize_soft_compare(needle)
    if not soft or not haystack_soft:
        return False
    pattern = r"(?<![a-z0-9])" + r"\s+".join(re.escape(part) for part in soft.split()) + r"(?![a-z0-9])"
    return re.search(pattern, haystack_soft) is not None


def _is_short_numeric_identity(raw_value: object) -> bool:
    text = _normalize_soft_compare(raw_value)
    return bool(text) and text.isdigit() and len(text) <= 2


def _soft_numeric_token_hit(needle: str, haystack_text: str) -> bool:
    token = _normalize_soft_compare(needle)
    if not token or not token.isdigit() or not haystack_text:
        return False
    return re.search(rf"(?<![0-9]){re.escape(token)}(?![0-9])", haystack_text) is not None


def _popup_guard_hits_object(raw_value: object) -> dict:
    if isinstance(raw_value, dict):
        return raw_value
    text = _coerce_excel_text(raw_value).strip()
    if not text:
        return {}
    try:
        payload = json.loads(text)
    except Exception:
        return {}
    return payload if isinstance(payload, dict) else {}


def _popup_guard_confidence_score(status_value: object, hits_value: object) -> int:
    status = _normalize_soft_compare(status_value).replace(" ", "")
    hits = _popup_guard_hits_object(hits_value)
    score = 0
    if "matchedprimary" in status:
        score += 7
    elif "matchedexactsymbolcontext" in status:
        score += 6
    elif "matchedfallbacksymbol" in status or "matchedsecondarysymbol" in status:
        score += 5
    elif "matchedfallbacksoden" in status or "matchedsecondarysoden" in status:
        score += 4
    elif "matchedexactrowdownloadcontrol" in status:
        score += 2
    if bool(hits.get("so_ky_hieu")):
        score += 2
    if bool(hits.get("agency")):
        score += 1
    if bool(hits.get("so_den")):
        score += 1
    return score


def _extract_document_identity_text(file_path: str, max_chars: int = 12000) -> tuple[str, str]:
    """Best-effort text extraction for identity guard (PDF/DOCX)."""
    ext = os.path.splitext(str(file_path or ""))[1].lower()
    if ext == ".pdf":
        if pypdf is None:
            return "", "pdf_parser_unavailable"
        try:
            reader = pypdf.PdfReader(file_path)
        except Exception as exc:
            return "", f"pdf_open_error:{exc.__class__.__name__}"
        chunks: list[str] = []
        total = 0
        for page in list(getattr(reader, "pages", [])[:2]):
            try:
                piece = str(page.extract_text() or "").strip()
            except Exception:
                piece = ""
            if not piece:
                continue
            chunks.append(piece)
            total += len(piece)
            if total >= max_chars:
                break
        return "\n".join(chunks)[:max_chars], "pdf"
    if ext == ".docx":
        if DocxDocument is None:
            return "", "docx_parser_unavailable"
        try:
            doc = DocxDocument(file_path)
        except Exception as exc:
            return "", f"docx_open_error:{exc.__class__.__name__}"
        chunks: list[str] = []
        total = 0
        for para in list(getattr(doc, "paragraphs", [])[:250]):
            piece = str(getattr(para, "text", "") or "").strip()
            if not piece:
                continue
            chunks.append(piece)
            total += len(piece)
            if total >= max_chars:
                break
        return "\n".join(chunks)[:max_chars], "docx"
    return "", f"unsupported_ext:{ext or 'none'}"


def _download_content_identity_reject_reason(row: dict, candidate_path: str) -> tuple[str, dict]:
    """
    Validate downloaded document content against row identity.
    Returns reject reason when content clearly belongs to another record.
    """
    if not candidate_path or not os.path.isfile(candidate_path):
        return "", {}

    ext = os.path.splitext(candidate_path)[1].lower()
    if ext not in {".pdf", ".docx"}:
        return "", {}

    symbol_raw = _coerce_excel_text(row.get("so_ky_hieu_col", row.get("so_ky_hieu", ""))).strip()
    so_den_raw = _coerce_excel_text(row.get("so_den", "")).strip()
    agency_raw = _coerce_excel_text(
        _row_resolved_download_agency_name(row) or row.get("don_vi_ban_hanh_col", "")
    ).strip()

    # No identity anchors -> skip content guard.
    if not (symbol_raw or so_den_raw or agency_raw):
        return "", {}

    extracted_text, parser_tag = _extract_document_identity_text(candidate_path)
    soft_text = _normalize_soft_compare(extracted_text)
    if len(soft_text) < 24:
        return "", {
            "check": "skipped_text_unavailable",
            "parser": parser_tag,
            "text_len": len(soft_text),
        }

    symbol_soft = _normalize_soft_compare(symbol_raw).replace(" ", "")
    so_den_soft = _normalize_soft_compare(so_den_raw).replace(" ", "")
    agency_soft = _normalize_soft_compare(agency_raw)

    has_symbol = len(symbol_soft) >= 3
    has_so_den = bool(so_den_soft)
    has_agency = len(agency_soft) >= 5

    symbol_hit = has_symbol and _soft_phrase_hit(symbol_raw, soft_text)
    short_numeric_so_den = _is_short_numeric_identity(so_den_raw)
    so_den_hit = has_so_den and (
        _soft_numeric_token_hit(so_den_raw, extracted_text)
        if short_numeric_so_den
        else _soft_phrase_hit(so_den_raw, soft_text)
    )
    agency_hit = has_agency and _soft_phrase_hit(agency_raw, soft_text)

    symbol_strong = bool(symbol_soft and (not symbol_soft.isdigit() or len(symbol_soft) >= 6))
    score = (2 if (symbol_hit and symbol_strong) else 1 if symbol_hit else 0)
    score += 1 if so_den_hit else 0
    score += 1 if agency_hit else 0

    required_score = 1
    if has_symbol and symbol_strong:
        required_score = 2
    elif has_symbol and not symbol_strong:
        required_score = 1
    elif has_so_den and has_agency:
        required_score = 2

    if score >= required_score:
        return "", {
            "check": "pass",
            "parser": parser_tag,
            "score": score,
            "required_score": required_score,
            "symbol_hit": symbol_hit,
            "so_den_hit": so_den_hit,
            "agency_hit": agency_hit,
        }

    strong_mismatch = False
    if has_symbol and has_agency and (not symbol_hit) and (not agency_hit):
        strong_mismatch = True
    elif has_symbol and symbol_strong and has_so_den and (not symbol_hit) and (not so_den_hit):
        strong_mismatch = True
    elif has_symbol and symbol_strong and (not symbol_hit) and (not so_den_hit) and (not agency_hit):
        strong_mismatch = True
    elif score <= 0 and has_symbol and symbol_strong:
        strong_mismatch = True

    if not strong_mismatch:
        return "", {
            "check": "weak_signal_skip",
            "parser": parser_tag,
            "score": score,
            "required_score": required_score,
            "symbol_hit": symbol_hit,
            "so_den_hit": so_den_hit,
            "agency_hit": agency_hit,
        }

    preview = re.sub(r"\s+", " ", extracted_text).strip()[:320]
    detail = {
        "check": "reject",
        "parser": parser_tag,
        "score": score,
        "required_score": required_score,
        "symbol_expected": symbol_raw,
        "so_den_expected": so_den_raw,
        "agency_expected": agency_raw,
        "symbol_hit": symbol_hit,
        "so_den_hit": so_den_hit,
        "agency_hit": agency_hit,
        "text_preview": preview,
    }
    return "content_identity_mismatch", detail


def _mark_portal_match_hint(
    row: Optional[dict],
    source: str,
    *,
    exact: bool = False,
    current_page: Optional[int] = None,
) -> None:
    if not isinstance(row, dict):
        return
    row["_portal_match_hint"] = str(source or "").strip()
    row["_portal_match_exact"] = bool(exact)
    if isinstance(current_page, int) and current_page > 0:
        row["_portal_match_page"] = current_page


def _popup_text_looks_like_list_shell(text: str) -> bool:
    soft = _normalize_soft_compare(text)
    if not soft:
        return False
    markers = [
        "van ban den cho xu ly",
        "tim kiem nang cao",
        "so den",
        "so ky hieu",
        "trich yeu",
        "cap nhat so dem menu",
    ]
    hits = sum(1 for marker in markers if marker in soft)
    return hits >= 3


async def _new_portal_has_detail_surface(popup_scope, actual_page: Optional[Page] = None) -> bool:
    """Detect whether the current NEW PORTAL surface is a real detail view, not just the inbox/list shell."""
    js = """
        (selectors) => {
            const visible = (el) => {
                if (!el) return false;
                const style = window.getComputedStyle(el);
                const rect = el.getBoundingClientRect();
                return style && style.visibility !== 'hidden' && style.display !== 'none'
                    && rect.width > 0 && rect.height > 0;
            };
            return selectors.some((sel) => {
                try { return Array.from(document.querySelectorAll(sel)).some(visible); }
                catch (e) { return false; }
            });
        }
    """
    selectors = [
        ".ui-dialog",
        ".modal.show",
        ".modal.in",
        "#divDetail",
        ".ui-dialog-content",
        "[role='dialog']",
        "#download",
        "#secondaryDownload",
        "span.download[onclick*='downloadFileAttach(']",
        "span.download[onclick*='filedownload(']",
        "span[onclick*='downloadFileAttach(']",
        "span[onclick*='filedownload(']",
        "a[onclick*='downloadFileAttach(']",
        "a[onclick*='filedownload(']",
        "iframe[src*='.pdf']",
        "embed[type*='pdf']",
        "object[data*='.pdf']",
        "a[href*='.pdf']",
        "a[href*='download']",
    ]
    scopes = [popup_scope]
    if actual_page is not None and actual_page is not popup_scope:
        scopes.append(actual_page)
    for scope in scopes:
        try:
            if await scope.evaluate(js, selectors):
                return True
        except Exception:
            continue
    return False


def _date_identity_tokens(raw_value: object) -> list[str]:
    parsed = _parse_date_value(raw_value, default_today=False)
    raw_text = _coerce_excel_text(raw_value).strip()
    candidates: list[str] = []
    if parsed:
        candidates.extend(
            [
                parsed.strftime("%d/%m/%Y"),
                parsed.strftime("%d-%m-%Y"),
                parsed.strftime("%d.%m.%Y"),
                parsed.strftime("%Y-%m-%d"),
            ]
        )
    if raw_text:
        candidates.extend([raw_text, raw_text[:10]])
    tokens: list[str] = []
    for candidate in candidates:
        soft = _normalize_soft_compare(candidate)
        if soft and soft not in tokens:
            tokens.append(soft)
    return tokens


def _record_popup_guard_result(
    row: Optional[dict],
    *,
    status: str,
    message: str,
    popup_text: str = "",
    so_den_hit: Optional[bool] = None,
    so_ky_hieu_hit: Optional[bool] = None,
    agency_hit: Optional[bool] = None,
    ngay_den_hit: Optional[bool] = None,
) -> None:
    if not isinstance(row, dict):
        return
    preview = _clean_cell_text(popup_text)
    if len(preview) > 280:
        preview = preview[:277].rstrip() + "..."
    _merge_row_bot_metadata(
        row,
        popup_guard_status=status,
        popup_guard_message=message,
        popup_guard_checked_at=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        popup_guard_expected_so_den=_coerce_excel_text(row.get("so_den", "")).strip(),
        popup_guard_expected_symbol=_coerce_excel_text(row.get("so_ky_hieu_col", "")).strip(),
        popup_guard_expected_agency=_coerce_excel_text(row.get("don_vi_ban_hanh_col", "")).strip(),
        popup_guard_expected_ngay_den=_coerce_excel_text(row.get("ngay_den_col", "")).strip(),
        popup_guard_hits={
            "so_den": bool(so_den_hit) if so_den_hit is not None else None,
            "so_ky_hieu": bool(so_ky_hieu_hit) if so_ky_hieu_hit is not None else None,
            "agency": bool(agency_hit) if agency_hit is not None else None,
            "ngay_den": bool(ngay_den_hit) if ngay_den_hit is not None else None,
        },
        popup_guard_popup_preview=preview,
    )


def _write_popup_guard_audit(rows: list[dict], excel_path: str) -> str:
    if not rows or not excel_path:
        return ""
    audit_rows = []
    for row in rows:
        meta = _parse_bot_metadata(row.get("Bot_Metadata", "{}"))
        hits = meta.get("popup_guard_hits", {})
        audit_rows.append(
            {
                "Record ID": _coerce_excel_text(row.get("Record_ID", "")),
                "Số đến": _coerce_excel_text(row.get("so_den", "")),
                "ký hiệu": _coerce_excel_text(row.get("so_ky_hieu_col", "")),
                "cơ quan ban hành": _coerce_excel_text(row.get("don_vi_ban_hanh_col", "")),
                "ngày đến": _coerce_excel_text(row.get("ngay_den_col", "")),
                "status": _coerce_excel_text(row.get("status", "")),
                "popup_guard_status": _coerce_excel_text(meta.get("popup_guard_status", "")),
                "popup_guard_message": _coerce_excel_text(meta.get("popup_guard_message", "")),
                "popup_guard_checked_at": _coerce_excel_text(meta.get("popup_guard_checked_at", "")),
                "popup_guard_hits": json.dumps(hits, ensure_ascii=False) if hits else "",
                "tridrecord": _coerce_excel_text(row.get("tridrecord", "")),
                "attachment_summary": _coerce_excel_text(row.get("attachment_summary", "")),
                "download_path": _excel_download_path_text(row),
            }
        )
    audit_path = os.path.splitext(excel_path)[0] + "_popup_guard_audit.csv"
    pd.DataFrame(audit_rows).to_csv(audit_path, index=False, encoding="utf-8-sig")
    logger.info("[PopupGuardAudit] saved path=%s rows=%s", audit_path, len(audit_rows))
    return audit_path


def _attachment_summary_text(stats: dict) -> str:
    return (
        f"total={int(stats.get('total', 0) or 0)} | "
        f"pdf={int(stats.get('pdf', 0) or 0)} | "
        f"word={int(stats.get('word', 0) or 0)} | "
        f"other={int(stats.get('other', 0) or 0)}"
    )


async def _read_new_portal_action_fields(popup_scope, actual_page: Page) -> dict:
    """
    Capture NEW PORTAL action availability for Excel mapping columns.
    Values are short by design so they do not distract in the main sheet.
    """
    default_payload = {
        "tra_lai_vb_col": "KHONG",
        "chuyen_xu_ly_col": "KHONG",
        "van_ban_tra_loi_col": "KHONG",
    }
    js = """
        () => {
            const normalize = (value) => (value || '')
                .normalize('NFD')
                .replace(/[\\u0300-\\u036f]/g, '')
                .toLowerCase()
                .replace(/\\s+/g, ' ')
                .trim();
            const flatten = (value) => normalize(value).replace(/\\s+/g, '');
            const isVisible = (el) => {
                if (!el) return false;
                const rect = el.getBoundingClientRect();
                const style = window.getComputedStyle(el);
                return style
                    && style.display !== 'none'
                    && style.visibility !== 'hidden'
                    && rect.width > 0
                    && rect.height > 0;
            };
            const nodes = Array.from(document.querySelectorAll('a, button, span, div, li, [role="button"]'));
            const visibleTexts = [];
            for (const node of nodes) {
                if (!isVisible(node)) continue;
                const text = (node.innerText || node.textContent || '').replace(/\\s+/g, ' ').trim();
                if (!text || text.length > 200) continue;
                visibleTexts.push(text);
            }
            const hasToken = (token) => {
                const needle = String(token || '').toLowerCase();
                return visibleTexts.some((text) => flatten(text).includes(needle));
            };

            const genericNoiseTokens = [
                'doimatkhau', 'dangxuat', 'tailtatca', 'tailieuhuongdan',
                'videohuongdan', 'khongchon', 'tenhoso', 'mahoso',
                'sotdenchoxuly', 'vanbandenchoxuly', 'vanbandauly',
                'vanbandatralai', 'vanbanxemd e biet', 'khong', 'co'
            ];
            const isNoiseText = (text) => {
                const compact = flatten(text);
                if (!compact) return true;
                if (compact.length > 180) return true;
                return genericNoiseTokens.some((token) => compact.includes(token));
            };
            const uniquePush = (bucket, seen, text) => {
                const cleaned = (text || '').replace(/\\s+/g, ' ').trim();
                const compact = flatten(cleaned);
                if (!cleaned || !compact) return;
                if (compact.includes('vanbantraloi')) return;
                if (isNoiseText(cleaned)) return;
                if (seen.has(compact)) return;
                seen.add(compact);
                bucket.push(cleaned);
            };
            const responseItems = [];
            const seen = new Set();
            const replyAnchors = nodes.filter((node) => {
                if (!isVisible(node)) return false;
                const text = (node.innerText || node.textContent || '').replace(/\\s+/g, ' ').trim();
                return flatten(text).includes('vanbantraloi');
            });
            const scopedRoots = [];
            for (const anchor of replyAnchors) {
                let current = anchor;
                let hops = 0;
                while (current && hops < 6) {
                    const selectorHit = current.matches && current.matches(
                        '.dropdown, .dropdown-menu, .menu, [role="menu"], .show, .open, td, tr, li, ul, div'
                    );
                    if (selectorHit) {
                        scopedRoots.push(current);
                    }
                    current = current.parentElement;
                    hops += 1;
                }
            }
            const scopedCandidates = [];
            for (const root of scopedRoots) {
                const localNodes = Array.from(root.querySelectorAll(
                    'a, button, span, div, li, [role="button"], [role="menuitem"]'
                ));
                for (const node of localNodes) {
                    if (!isVisible(node)) continue;
                    scopedCandidates.push(node);
                }
            }
            for (const node of scopedCandidates) {
                const text = (node.innerText || node.textContent || '').replace(/\\s+/g, ' ').trim();
                uniquePush(responseItems, seen, text);
            }
            if (responseItems.length === 0) {
                const candidates = Array.from(document.querySelectorAll(
                    '.dropdown-menu a, .dropdown-menu li, ul[role="menu"] a, [role="menuitem"], .open a, .show a'
                ));
                for (const node of candidates) {
                    if (!isVisible(node)) continue;
                    const text = (node.innerText || node.textContent || '').replace(/\\s+/g, ' ').trim();
                    uniquePush(responseItems, seen, text);
                }
            }

            const hasTraLai = hasToken('tralaivb');
            const hasChuyen = hasToken('chuyenxuly') || hasToken('chuyenvanban');
            const hasReply = hasToken('vanbantraloi');
            let replyValue = 'KHONG';
            if (responseItems.length > 0) {
                replyValue = responseItems.slice(0, 8).join(' | ');
            } else if (hasReply) {
                replyValue = 'CO';
            }

            return {
                tra_lai_vb_col: hasTraLai ? 'CO' : 'KHONG',
                chuyen_xu_ly_col: hasChuyen ? 'CO' : 'KHONG',
                van_ban_tra_loi_col: replyValue,
            };
        }
    """
    for _, scope in _portal_download_scopes(popup_scope, actual_page):
        try:
            payload = await scope.evaluate(js)
        except Exception:
            continue
        if not isinstance(payload, dict):
            continue
        merged = dict(default_payload)
        for key in ("tra_lai_vb_col", "chuyen_xu_ly_col", "van_ban_tra_loi_col"):
            text = _clean_cell_text(payload.get(key, ""))
            if text:
                merged[key] = text
        if any(merged.get(key, "KHONG") != "KHONG" for key in merged):
            return merged
    return dict(default_payload)


async def _read_new_portal_attachment_stats(popup_scope, actual_page: Page) -> dict:
    stats = {"total": 0, "pdf": 0, "word": 0, "other": 0}
    js = """
        () => (document.body && document.body.innerText) ? document.body.innerText : ''
    """
    for _, scope in _portal_download_scopes(popup_scope, actual_page):
        try:
            raw_text = await scope.evaluate(js)
        except Exception:
            continue
        normalized = _normalize(raw_text or "")
        if not normalized:
            continue

        def _count(marker: str) -> int:
            match = re.search(rf"{marker}\\((\\d+)\\)", normalized, flags=re.I)
            return int(match.group(1)) if match else 0

        pdf = _count("tailieupdf")
        word = _count("tailieuword")
        excel = _count("tailieuexcel")
        image = _count("hinhanhdinhkem")
        other = _count("teptinkhac")
        total = pdf + word + excel + image + other
        if total > 0:
            stats["pdf"] = pdf
            stats["word"] = word
            stats["other"] = excel + image + other
            stats["total"] = total
            break
    return stats


async def _expand_new_portal_attachment_groups(popup_scope, actual_page: Page) -> list[str]:
    clicked_headers: list[str] = []
    js = """
        () => {
            const normalize = (value) => (value || '')
                .normalize('NFD')
                .replace(/[\\u0300-\\u036f]/g, '')
                .toLowerCase()
                .replace(/\\s+/g, '');
            const isVisible = (el) => {
                if (!el) return false;
                const rect = el.getBoundingClientRect();
                const style = window.getComputedStyle(el);
                return style && style.display !== 'none' && style.visibility !== 'hidden'
                    && rect.width > 0 && rect.height > 0;
            };
            const markers = [
                'tailieuword',
                'tailieupdf',
                'tailieuexcel',
                'hinhanhdinhkem',
                'teptinkhac'
            ];
            const clicked = [];
            const seen = new Set();
            const nodes = Array.from(document.querySelectorAll('a, button, span, div, td'));
            for (const el of nodes) {
                if (!isVisible(el)) continue;
                const text = (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim();
                if (!text || seen.has(text)) continue;
                const norm = normalize(text);
                if (!markers.some((marker) => norm.includes(marker))) continue;
                const countMatch = norm.match(/\\((\\d+)\\)/);
                if (!countMatch || Number(countMatch[1]) <= 0) continue;
                const expanded = String(el.getAttribute('aria-expanded') || '').toLowerCase() === 'true';
                if (expanded) {
                    seen.add(text);
                    continue;
                }
                try {
                    el.click();
                    clicked.push(text);
                    seen.add(text);
                } catch (err) {
                    // ignore and continue
                }
            }
            return clicked;
        }
    """
    for _, scope in _portal_download_scopes(popup_scope, actual_page):
        try:
            part = await scope.evaluate(js)
        except Exception:
            continue
        if isinstance(part, list):
            clicked_headers.extend(
                str(item or "").strip() for item in part if str(item or "").strip()
            )
    if clicked_headers:
        await asyncio.sleep(0.35)
    return clicked_headers


async def _collect_new_portal_attachment_candidates(
    popup_scope,
    actual_page: Page,
    *,
    row: Optional[dict] = None,
) -> list[dict]:
    identity = _new_portal_row_identity(row)
    js = """
        ([scopeName, identity]) => {
            const normalize = (value) => String(value || '')
                .normalize('NFD')
                .replace(/[\\u0300-\\u036f]/g, '')
                .toLowerCase()
                .replace(/[\\u2013\\u2014\\u2212\\u2010\\u2011]/g, '-')
                .replace(/[^a-z0-9]+/g, ' ')
                .replace(/\\s+/g, ' ')
                .trim();
            const isVisible = (el) => {
                if (!el) return false;
                const rect = el.getBoundingClientRect();
                const style = window.getComputedStyle(el);
                return style && style.display !== 'none' && style.visibility !== 'hidden'
                    && rect.width > 0 && rect.height > 0;
            };
            const expectedSymbol = normalize(identity && identity.symbol_raw);
            const expectedSoDen = normalize(identity && identity.so_den_raw);
            const expectedAgency = normalize(identity && identity.agency_raw);
            const looksLikeListShell = (text) => {
                const soft = normalize(text);
                if (!soft) return false;
                const markers = [
                    'van ban den cho xu ly',
                    'tim kiem nang cao',
                    'so den',
                    'so ky hieu',
                    'trich yeu',
                    'cap nhat so dem menu',
                ];
                let hits = 0;
                for (const marker of markers) {
                    if (soft.includes(marker)) hits += 1;
                }
                return hits >= 3;
            };
            const uniq = [];
            const seenNode = new Set();
            const selectors = [
                '#div_file_attach_dsvb span[onclick*="downloadFileAttach"]',
                '#div_file_attach_dsvb span[onclick*="filedownload"]',
                '#fileatt_detail_popup_vbden span[onclick*="filedownload"]',
                '#vbden_detail_file_doc_attached span[onclick*="filedownload"]',
                '#vbden_detail_file_doc_related span[onclick*="filedownload"]',
                'span.download[onclick*="filedownload"]',
                'span.download[onclick*="downloadFileAttach"]',
                'span[onclick*="downloadFileAttach"]',
                'span[onclick*="filedownload"]',
                'a[onclick*="downloadFileAttach"]',
                'a[onclick*="filedownload"]',
                'button[onclick*="downloadFileAttach"]',
                'button[onclick*="filedownload"]'
            ];
            for (const selector of selectors) {
                for (const node of document.querySelectorAll(selector)) {
                    if (seenNode.has(node)) continue;
                    seenNode.add(node);
                    uniq.push(node);
                }
            }
            const out = [];
            let index = 0;
            for (const node of uniq) {
                const el = node.closest('a, button, [role="button"], [role="link"], [onclick], [data-url], [data-href], [data-file]') || node;
                const domId = `${scopeName}_${++index}`;
                el.setAttribute('data-stc-download-id', domId);
                const parent = el.closest('tr, li, td, .attachment, .file-item, .list-group-item, .media, .row, div');
                const bucket = el.closest('#div_file_attach_dsvb, #fileatt_detail_popup_vbden, #vbden_detail_file_doc_attached, #vbden_detail_file_doc_related');
                const root = bucket || el.closest('.ui-dialog, .modal, #divDetail, [role="dialog"], .modal-dialog, .modal-content') || document.body;
                if (root && !root.hasAttribute('data-stc-root-id')) {
                    root.setAttribute('data-stc-root-id', `${scopeName}_root_${index}`);
                }
                const rootText = root ? (root.innerText || root.textContent || '').replace(/\\s+/g, ' ').trim() : '';
                const rootSoft = normalize(rootText);
                const rootVisible = isVisible(root || el);
                const rootSymbolHit = !!expectedSymbol && !!rootSoft && rootSoft.includes(expectedSymbol);
                const rootSoDenHit = !!expectedSoDen && !!rootSoft && rootSoft.includes(expectedSoDen);
                const rootAgencyHit = !!expectedAgency && !!rootSoft && rootSoft.includes(expectedAgency);
                out.push({
                    dom_id: domId,
                    tag: (el.tagName || '').toLowerCase(),
                    text: (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim(),
                    title: (el.getAttribute('title') || '').replace(/\\s+/g, ' ').trim(),
                    href: (el.getAttribute('href') || '').trim(),
                    onclick: (el.getAttribute('onclick') || '').trim(),
                    data_url: (el.getAttribute('data-url') || '').trim(),
                    data_href: (el.getAttribute('data-href') || '').trim(),
                    data_file: (el.getAttribute('data-file') || '').trim(),
                    cls: (el.getAttribute('class') || '').trim(),
                    visible: isVisible(el),
                    bucket_id: bucket ? (bucket.getAttribute('id') || '').trim() : '',
                    container_text: parent ? (parent.innerText || parent.textContent || '').replace(/\\s+/g, ' ').trim() : '',
                    root_key: root ? (root.getAttribute('data-stc-root-id') || '') : '',
                    root_tag: root ? (root.tagName || '').toLowerCase() : '',
                    root_id: root ? (root.getAttribute('id') || '').trim() : '',
                    root_class: root ? (root.getAttribute('class') || '').trim() : '',
                    root_visible: rootVisible,
                    root_bucket_id: bucket ? (bucket.getAttribute('id') || '').trim() : '',
                    root_list_shell: looksLikeListShell(rootText),
                    root_symbol_hit: rootSymbolHit,
                    root_so_den_hit: rootSoDenHit,
                    root_agency_hit: rootAgencyHit,
                    root_text_preview: rootText.slice(0, 600)
                });
            }
            return out;
        }
    """
    candidates: list[dict] = []
    seen_keys: set[str] = set()
    for scope_name, scope in _portal_download_scopes(popup_scope, actual_page):
        try:
            raw_items = await scope.evaluate(
                js,
                [
                    scope_name,
                    {
                        "symbol_raw": identity.get("symbol_raw", ""),
                        "so_den_raw": identity.get("so_den_raw", ""),
                        "agency_raw": identity.get("agency_raw", ""),
                    },
                ],
            )
        except Exception:
            continue
        for item in raw_items or []:
            text = str(item.get("text", "") or "").strip()
            title = str(item.get("title", "") or "").strip()
            href = str(item.get("href", "") or "").strip()
            onclick = str(item.get("onclick", "") or "").strip()
            data_url = str(item.get("data_url", "") or "").strip()
            data_href = str(item.get("data_href", "") or "").strip()
            data_file = str(item.get("data_file", "") or "").strip()
            bucket_id = str(item.get("bucket_id", "") or "").strip()
            container_text = str(item.get("container_text", "") or "").strip()
            onclick_lower = onclick.lower()
            if "zipfiledownload" in onclick_lower or "zipfile" in onclick_lower:
                continue
            is_file_download_call = bool(
                re.search(
                    r"\b(downloadfileattach|filedownload|filedownloadcheckrole)\s*\(",
                    onclick,
                    flags=re.I,
                )
            )
            if not is_file_download_call:
                continue
            download_path, download_name = _extract_new_portal_download_call(onclick)
            blob = " ".join(
                part
                for part in (
                    text,
                    title,
                    href,
                    onclick,
                    data_url,
                    data_href,
                    data_file,
                    container_text,
                )
                if part
            )
            filename_hint = _extract_attachment_filename(
                download_name,
                text,
                title,
                href,
                onclick,
                data_url,
                data_href,
                data_file,
                container_text,
            )
            if not filename_hint:
                continue
            normalized_blob = _normalize(blob)
            if "nenvaitaitatca" in normalized_blob or "taitatca" in normalized_blob:
                continue
            ext = os.path.splitext(filename_hint)[1].lower()
            key = "|".join(
                [
                    download_path or href or data_url or data_href or data_file or onclick or "",
                    filename_hint.lower(),
                ]
            )
            if key in seen_keys:
                continue
            seen_keys.add(key)
            candidates.append(
                {
                    "scope": scope,
                    "scope_name": scope_name,
                    "dom_id": str(item.get("dom_id", "") or "").strip(),
                    "text": text,
                    "title": title,
                    "href": href,
                    "onclick": onclick,
                    "data_url": data_url,
                    "data_href": data_href,
                    "data_file": data_file,
                    "visible": bool(item.get("visible")),
                    "download_path": download_path,
                    "download_name": download_name,
                    "bucket_id": bucket_id,
                    "container_text": container_text,
                    "filename_hint": filename_hint,
                    "ext": ext,
                    "kind": _attachment_kind_from_ext(ext),
                    "root_key": str(item.get("root_key", "") or "").strip(),
                    "root_tag": str(item.get("root_tag", "") or "").strip(),
                    "root_id": str(item.get("root_id", "") or "").strip(),
                    "root_class": str(item.get("root_class", "") or "").strip(),
                    "root_visible": bool(item.get("root_visible")),
                    "root_bucket_id": str(item.get("root_bucket_id", "") or "").strip(),
                    "root_list_shell": bool(item.get("root_list_shell")),
                    "root_symbol_hit": bool(item.get("root_symbol_hit")),
                    "root_so_den_hit": bool(item.get("root_so_den_hit")),
                    "root_agency_hit": bool(item.get("root_agency_hit")),
                    "root_text_preview": str(item.get("root_text_preview", "") or "").strip(),
                }
            )
    candidates.sort(
        key=lambda item: (
            {
                "div_file_attach_dsvb": 0,
                "fileatt_detail_popup_vbden": 1,
                "vbden_detail_file_doc_attached": 2,
                "vbden_detail_file_doc_related": 3,
            }.get(str(item.get("bucket_id", "")), 9),
            str(item.get("filename_hint", "")).lower(),
        )
    )
    return candidates


async def _trigger_new_portal_attachment_candidate(scope, candidate: dict) -> tuple[bool, str]:
    """
    NEW PORTAL exposes the correct per-file download on hidden DOM nodes.
    We intentionally bypass visibility checks here so the bot does not drift
    into the wrong zip-all fallback when the real action is still present.
    """
    dom_id = str(candidate.get("dom_id", "") or "").strip()
    download_path = str(candidate.get("download_path", "") or "").strip()
    download_name = str(candidate.get("download_name", "") or "").strip()
    onclick = str(candidate.get("onclick", "") or "").strip()

    if dom_id:
        try:
            locator = scope.locator(f"[data-stc-download-id='{dom_id}']").first
            if await locator.count() > 0:
                result = await locator.evaluate("""(el) => {
                        try {
                            el.click();
                            return { ok: true, method: 'element.click' };
                        } catch (err) {
                            return { ok: false, error: String(err && err.message || err) };
                        }
                    }""")
                if isinstance(result, dict) and result.get("ok"):
                    return True, str(result.get("method", "element.click"))
        except Exception as exc:
            logger.info(
                "[NewPortalDownload] hidden element click failed dom_id=%s err=%s",
                dom_id,
                exc,
            )

    if download_path and download_name:
        try:
            result = await scope.evaluate(
                """
                (args) => {
                    const [path, name, rawOnclick] = args;
                    const orderedNames = [];
                    const match = String(rawOnclick || '').match(
                        /\\b(downloadFileAttach|filedownload|filedownloadCheckRole)\\s*\\(/i
                    );
                    if (match && match[1]) orderedNames.push(match[1]);
                    orderedNames.push('downloadFileAttach', 'filedownload', 'filedownloadCheckRole');
                    const seen = new Set();
                    for (const fnName of orderedNames) {
                        const key = String(fnName || '');
                        if (!key || seen.has(key.toLowerCase())) continue;
                        seen.add(key.toLowerCase());
                        const fn = window[key];
                        if (typeof fn === 'function') {
                            fn(path, name);
                            return { ok: true, method: `window.${key}` };
                        }
                    }
                    return { ok: false, error: 'download function not found on window' };
                }
                """,
                [download_path, download_name, onclick],
            )
            if isinstance(result, dict) and result.get("ok"):
                return True, str(result.get("method", "window.downloadFileAttach"))
            if isinstance(result, dict) and result.get("error"):
                return False, str(result.get("error"))
        except Exception as exc:
            return False, f"window download invocation failed: {exc}"

    return False, "no usable download trigger for candidate"


async def _download_new_portal_individual_attachments(
    popup_scope,
    actual_page: Page,
    download_dir: str,
    *,
    download_timeout: float,
    target_folder: Optional[str],
    target_base: Optional[str],
    collector: Optional["CollectionBehaviorBot"],
    row: Optional[dict],
) -> tuple[bool, Optional[str], Optional[str], dict]:
    stats = await _read_new_portal_attachment_stats(popup_scope, actual_page)
    expanded_groups = await _expand_new_portal_attachment_groups(popup_scope, actual_page)
    candidates = await _collect_new_portal_attachment_candidates(
        popup_scope,
        actual_page,
        row=row,
    )
    expected_total = int(stats.get("total", 0) or 0)
    logger.info(
        "[NewPortalDownload] attachment stats=%s candidates=%s names=%s",
        _attachment_summary_text(stats),
        len(candidates),
        [item.get("filename_hint", "") for item in candidates[:8]],
    )
    if expected_total > 0 and len(candidates) > expected_total:
        logger.warning(
            "[NewPortalDownload] candidate_guard trimming %s candidates to expected_total=%s",
            len(candidates),
            expected_total,
        )
        candidates = candidates[:expected_total]
    if stats.get("total", 0) > 0 and not candidates:
        await _capture_download_control_snapshot(
            popup_scope,
            actual_page,
            label="new_portal_attachment_candidates_missing",
            row=row,
        )
    if stats.get("total", 0) <= 0 and candidates:
        stats = {
            "total": len(candidates),
            "pdf": sum(1 for item in candidates if item.get("kind") == "pdf"),
            "word": sum(1 for item in candidates if item.get("kind") == "word"),
            "other": sum(1 for item in candidates if item.get("kind") not in {"pdf", "word"}),
        }

    candidate_guard_info: dict = {}
    if row:
        candidates, candidate_guard_info = _filter_new_portal_attachment_candidates_for_row(
            candidates,
            row=row,
        )
        logger.info(
            "[NewPortalDownload] candidate_guard kept=%s rejected=%s root_score=%s weak=%s names=%s rejected=%s",
            candidate_guard_info.get("kept_count", 0),
            candidate_guard_info.get("rejected_count", 0),
            (candidate_guard_info.get("selected_root", {}) or {}).get("score", ""),
            candidate_guard_info.get("weak_context", False),
            candidate_guard_info.get("selected_names", []),
            candidate_guard_info.get("rejected_reasons", []),
        )
        _merge_row_bot_metadata(row, new_portal_candidate_guard=candidate_guard_info)
        if expected_total > 0 and len(candidates) > expected_total:
            logger.warning(
                "[NewPortalDownload] candidate_guard post-filter trimming %s candidates to expected_total=%s",
                len(candidates),
                expected_total,
            )
            candidates = candidates[:expected_total]
        if not candidates:
            err = (
                "New portal candidate guard rejected all attachment candidates; "
                "detail surface did not bind cleanly to the current document."
            )
            result = {
                "stats": stats,
                "expanded_groups": expanded_groups,
                "candidates": [],
                "saved_paths": [],
                "failures": [err],
                "guard": candidate_guard_info,
            }
            return False, None, err, result

    saved_paths: list[str] = []
    failures: list[str] = []
    for index, candidate in enumerate(candidates, 1):
        scope = candidate["scope"]
        item_name = candidate.get("filename_hint", "") or f"attachment_{index}"
        item_base = _attachment_target_base(target_base or "attachment", candidate, index)

        async def _trigger_item(scope=scope, candidate=candidate) -> bool:
            ok, method = await _trigger_new_portal_attachment_candidate(scope, candidate)
            if ok:
                logger.info(
                    "[NewPortalDownload] triggered attachment method=%s visible=%s file=%s",
                    method,
                    candidate.get("visible"),
                    item_name,
                )
                return True
            logger.info(
                "[NewPortalDownload] trigger failed visible=%s file=%s err=%s",
                candidate.get("visible"),
                item_name,
                method,
            )
            return False

        ok, saved_path, err = await _wait_for_download(
            actual_page=actual_page,
            trigger_fn=_trigger_item,
            download_dir=download_dir,
            timeout_s=min(float(download_timeout), 40.0),
            target_folder=target_folder,
            target_base=item_base,
            collector=collector,
            row=row,
            strategy="new_portal_item",
        )
        if ok and saved_path:
            saved_paths.append(saved_path)
        else:
            failures.append(f"{item_name}: {err or 'download failed'}")
        await asyncio.sleep(0.25)

    result = {
        "stats": stats,
        "expanded_groups": expanded_groups,
        "candidates": candidates,
        "saved_paths": saved_paths,
        "failures": failures,
        "guard": candidate_guard_info,
    }
    if saved_paths:
        return True, saved_paths[0], None if not failures else "; ".join(failures[:3]), result
    if stats.get("total", 0) > 0:
        return (
            False,
            None,
            "New portal co file dinh kem nhung khong tai duoc theo tung file; da khoa fallback zip de tranh tai sai.",
            result,
        )
    return False, None, "no new-portal attachment item detected", result


def _portal_download_strategy(portal_info: Optional[dict]) -> str:
    if not isinstance(portal_info, dict):
        return "legacy"
    text = " ".join(
        str(portal_info.get(key, "") or "") for key in ("name", "url", "portal_name", "portal_url")
    )
    lowered = text.lower()
    normalized = _normalize(text)
    if (
        "portal moi" in lowered
        or "portalmoi" in normalized
        or "lvb.tphcm.gov.vn" in lowered
        or "qlvb.tphcm.gov.vn" in lowered
        or "lvbtphcmgovvn" in normalized
        or "qlvbtphcmgovvn" in normalized
    ):
        return "new_portal"
    return "legacy"


def _download_selectors_for_strategy(strategy: str) -> tuple[str, ...]:
    if strategy == "new_portal":
        return tuple(dict.fromkeys((*_DOWNLOAD_FAST_SELECTORS, *_NEW_PORTAL_DOWNLOAD_SELECTORS)))
    return _DOWNLOAD_FAST_SELECTORS


async def _activate_new_portal_attachment_area(popup_scope, actual_page: Page) -> bool:
    """Portal Moi keeps attachment controls behind slightly different tabs/rows."""
    clicked = False
    scopes = []
    seen: set[int] = set()
    for scope in [popup_scope, actual_page, *getattr(actual_page, "frames", [])]:
        if id(scope) not in seen:
            scopes.append(scope)
            seen.add(id(scope))
    for scope in scopes:
        for selector in _NEW_PORTAL_ATTACHMENT_OPENERS:
            try:
                loc = scope.locator(selector)
                count = await loc.count()
                for idx in range(min(count, 2)):
                    item = loc.nth(idx)
                    if await item.is_visible(timeout=120):
                        await item.click(force=True)
                        clicked = True
                        await asyncio.sleep(0.35)
                        logger.info(
                            "[NewPortalDownload] opened attachment area selector=%s idx=%s",
                            selector,
                            idx,
                        )
                        break
                if clicked:
                    break
            except Exception:
                continue
        if clicked:
            break
    return clicked


async def _capture_download_control_snapshot(
    popup_scope,
    actual_page: Page,
    *,
    label: str,
    row: Optional[dict] = None,
) -> None:
    try:
        script_dir, _, _ = _layout_dirs()
        diag_dir = os.path.join(script_dir, "logs", "download_diagnostics")
        os.makedirs(diag_dir, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_label = re.sub(r"[^A-Za-z0-9_.-]+", "_", str(label or "download")).strip("_")
        path = os.path.join(diag_dir, f"{stamp}_{safe_label}.json")
        js = """
            () => {
                const visible = (el) => {
                    const rect = el.getBoundingClientRect();
                    const style = window.getComputedStyle(el);
                    return style && style.display !== 'none' && style.visibility !== 'hidden'
                        && rect.width > 0 && rect.height > 0;
                };
                const selectorSamples = [
                    '#download',
                    '#secondaryDownload',
                    '#div_file_attach_dsvb',
                    '#fileatt_detail_popup_vbden',
                    '#vbden_detail_file_doc_attached',
                    '#vbden_detail_file_doc_related',
                    '#zipall',
                    '#zipall_popup',
                    'span.download',
                    'span[onclick*="downloadFileAttach"]',
                    'span[onclick*="filedownload"]',
                    'a[onclick*="downloadFileAttach"]',
                    'a[onclick*="filedownload"]',
                    'button[onclick*="downloadFileAttach"]',
                    'button[onclick*="filedownload"]',
                    '.glyphicon-download',
                    '.fa-download'
                ];
                const nodes = Array.from(document.querySelectorAll('a, button, input, span, i, [role], [onclick]'))
                    .slice(0, 360)
                    .map((el) => {
                        const attrs = {};
                        for (const attr of Array.from(el.attributes || [])) {
                            if (/^(id|class|href|src|title|onclick|role|aria-label|data-)/i.test(attr.name)) {
                                attrs[attr.name] = String(attr.value || '').slice(0, 300);
                            }
                        }
                        return {
                            tag: el.tagName,
                            visible: visible(el),
                            text: (el.innerText || el.textContent || '').trim().slice(0, 220),
                            attrs,
                        };
                    })
                    .filter((item) => item.visible || JSON.stringify(item.attrs).match(/download|file|tai|dinh|attach|pdf|doc|xls/i));
                const selectorHits = {};
                for (const selector of selectorSamples) {
                    try {
                        selectorHits[selector] = Array.from(document.querySelectorAll(selector)).slice(0, 20).map((el) => ({
                            tag: el.tagName,
                            text: (el.innerText || el.textContent || '').trim().slice(0, 220),
                            onclick: (el.getAttribute && el.getAttribute('onclick')) || '',
                            title: (el.getAttribute && el.getAttribute('title')) || '',
                            href: (el.getAttribute && el.getAttribute('href')) || '',
                            visible: visible(el),
                        }));
                    } catch (err) {
                        selectorHits[selector] = [{ error: String(err) }];
                    }
                }
                return {
                    title: document.title || '',
                    body_text: (document.body && document.body.innerText ? document.body.innerText : '').slice(0, 6000),
                    nodes,
                    selector_hits: selectorHits,
                };
            }
        """
        payload = {
            "created": datetime.now().isoformat(timespec="seconds"),
            "label": label,
            "url": getattr(actual_page, "url", ""),
            "row": {
                "Record_ID": (row or {}).get("Record_ID", ""),
                "symbol": (row or {}).get("so_ky_hieu_col", ""),
                "so_den": (row or {}).get("so_den", ""),
            },
            "popup": [],
            "page": [],
            "frames": [],
        }
        try:
            payload["popup"] = await popup_scope.evaluate(js)
        except Exception as exc:
            payload["popup_error"] = str(exc)
        try:
            payload["page"] = await actual_page.evaluate(js)
        except Exception as exc:
            payload["page_error"] = str(exc)
        for frame in getattr(actual_page, "frames", []) or []:
            try:
                payload["frames"].append({"url": frame.url, "items": await frame.evaluate(js)})
            except Exception as exc:
                payload["frames"].append({"url": getattr(frame, "url", ""), "error": str(exc)})
        with open(path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        logger.warning("[DownloadDiag] wrote control snapshot: %s", path)
    except Exception as exc:
        logger.warning("[DownloadDiag] snapshot failed: %s", exc)


async def _wait_for_popup_download_ready(
    popup_scope,
    actual_page: Page,
    timeout_ms: int = 2500,
    *,
    download_strategy: str = "legacy",
) -> bool:
    """Wait briefly for obvious download controls instead of expensive network-idle waits."""
    deadline = time.monotonic() + max(0.2, timeout_ms / 1000)
    selectors = _download_selectors_for_strategy(download_strategy)
    js = """
        (selectors) => {
            const visible = (el) => {
                if (!el) return false;
                const style = window.getComputedStyle(el);
                const rect = el.getBoundingClientRect();
                return style && style.visibility !== 'hidden' && style.display !== 'none'
                    && rect.width > 0 && rect.height > 0;
            };
            return selectors.some((sel) => {
                try { return Array.from(document.querySelectorAll(sel)).some(visible); }
                catch (e) { return false; }
            });
        }
    """
    while time.monotonic() < deadline:
        scopes = [popup_scope, actual_page, *getattr(actual_page, "frames", [])]
        for scope in scopes:
            try:
                if await scope.evaluate(js, list(selectors)):
                    return True
            except Exception:
                continue
        await asyncio.sleep(0.15)
    return False


async def _wait_for_detail_or_download_ready(
    scope, actual_page: Page, timeout_ms: int = 6000
) -> str:
    """Wait for either the STC detail popup or a visible download control, whichever appears first."""
    start = time.monotonic()
    deadline = start + max(0.5, timeout_ms / 1000)
    dialog_selectors = (
        ".ui-dialog",
        ".modal.show",
        ".modal.in",
        "#divDetail",
        ".ui-dialog-content",
        "[role='dialog']",
    )
    js = """
        ([dialogSelectors, downloadSelectors]) => {
            const visible = (el) => {
                if (!el) return false;
                const style = window.getComputedStyle(el);
                const rect = el.getBoundingClientRect();
                return style && style.visibility !== 'hidden' && style.display !== 'none'
                    && rect.width > 0 && rect.height > 0;
            };
            const hasVisible = (selectors) => selectors.some((sel) => {
                try { return Array.from(document.querySelectorAll(sel)).some(visible); }
                catch (e) { return false; }
            });
            if (hasVisible(dialogSelectors)) return 'dialog';
            if (hasVisible(downloadSelectors)) return 'download';
            return '';
        }
    """
    while time.monotonic() < deadline:
        for target in [scope, actual_page, *getattr(actual_page, "frames", [])]:
            try:
                signal = await target.evaluate(
                    js, [list(dialog_selectors), list(_DOWNLOAD_FAST_SELECTORS)]
                )
                if signal:
                    logger.info(
                        "[PopupWait] signal=%s elapsed=%.2fs", signal, time.monotonic() - start
                    )
                    return str(signal)
            except Exception:
                continue
        await asyncio.sleep(0.15)
    logger.warning(
        "[PopupWait] no dialog/download signal after %.2fs; continuing guarded flow",
        time.monotonic() - start,
    )
    return ""


async def _resolve_detail_scope(scope):
    popup_scope = scope
    sel = ".ui-dialog:visible, .modal.show, .modal.in, #divDetail:visible"
    try:
        dialog = scope.locator(sel).first
        if await dialog.count() > 0 and await dialog.is_visible(timeout=500):
            popup_scope = dialog
    except Exception:
        pass
    return popup_scope


async def _locate_new_portal_detail_target(row_loc, row: dict, token_prefix: str) -> tuple[Optional[object], str]:
    token = f"{token_prefix}-{int(time.time() * 1000)}"
    title_text = _coerce_excel_text(row.get("trich_yeu_col", ""))
    symbol_text = _coerce_excel_text(row.get("so_ky_hieu_col", ""))
    so_den_text = _coerce_excel_text(row.get("so_den", ""))
    js = """
        (row, args) => {
            const [titleText, symbolText, soDenText, token] = args;
            const normalize = (value) => String(value || '')
                .normalize('NFD')
                .replace(/[\\u0300-\\u036f]/g, '')
                .toLowerCase()
                .replace(/\\s+/g, '');
            const titleNorm = normalize(titleText);
            const titlePrefix = titleNorm.slice(0, 42);
            const symbolNorm = normalize(symbolText);
            const soDenNorm = normalize(soDenText);
            const fileish = /\\.(pdf|doc|docx|xls|xlsx|ppt|pptx|zip|rar|7z|jpg|jpeg|png)$/i;
            const badNorms = ['file', 'tep', 'tailieu', 'pdf', 'word', 'excel', 'hinhanh', 'taitatca'];
            const cells = Array.from(row.querySelectorAll('td'));
            let best = null;
            let bestScore = -999;
            const isVisible = (el) => {
                if (!el) return false;
                const style = window.getComputedStyle(el);
                const rect = el.getBoundingClientRect();
                return style
                    && style.display !== 'none'
                    && style.visibility !== 'hidden'
                    && rect.width > 0
                    && rect.height > 0;
            };

            const bestClickableWithin = (td) => {
                if (!td) return null;
                const items = Array.from(td.querySelectorAll('a, button, [role="link"], [onclick]'));
                for (const item of items) {
                    if (isVisible(item)) return item;
                }
                return null;
            };

            const consider = (el, cellIndex, td) => {
                if (!el) return;
                if (!isVisible(el)) return;
                const text = String(el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim();
                const tdText = String((td && (td.innerText || td.textContent)) || '')
                    .replace(/\\s+/g, ' ')
                    .trim();
                const textOrCell = text || tdText;
                if (!textOrCell) return;
                const norm = normalize(text);
                const tdNorm = normalize(tdText);
                const clsNorm = normalize(el.getAttribute('class') || '');
                let score = 0;
                const tag = String(el.tagName || '').toLowerCase();

                if (soDenNorm && tdNorm === soDenNorm) score += 240;
                else if (soDenNorm && tdNorm.includes(soDenNorm)) score += 120;
                if (soDenNorm && norm === soDenNorm) score += 180;
                else if (soDenNorm && norm.includes(soDenNorm)) score += 90;

                if (titlePrefix && norm.includes(titlePrefix)) score += 14;
                else if (titleNorm && norm && (titleNorm.startsWith(norm.slice(0, Math.min(norm.length, 28))) || norm.startsWith(titleNorm.slice(0, Math.min(titleNorm.length, 28))))) score += 10;
                if (symbolNorm && norm.includes(symbolNorm)) score += 4;
                if (symbolNorm && tdNorm.includes(symbolNorm)) score += 10;
                if (cellIndex === 3 || cellIndex === 4 || cellIndex === 5) score += 8;
                else if (cellIndex === 2 || cellIndex === 6) score += 2;
                if (tag === 'a') score += 6;
                else if (tag === 'button') score += 3;
                if (el.getAttribute('href')) score += 5;
                if (el.getAttribute('onclick')) score += 4;
                if (clsNorm.includes('trichyeu')) score += 6;
                if (clsNorm.includes('soden') || clsNorm.includes('so den')) score += 40;
                if (clsNorm.includes('hide') || clsNorm.includes('sodendi')) score -= 10;
                if (/^\\d+$/.test(text)) score -= 8;
                if (badNorms.some((marker) => norm === marker || norm.startsWith(marker + '('))) score -= 7;
                if (fileish.test(text)) score -= 5;
                if (score > bestScore) {
                    best = el;
                    bestScore = score;
                }
            };

            cells.forEach((td, idx) => {
                const clickables = Array.from(td.querySelectorAll('a, button, [role="link"], [onclick]'));
                const tdNorm = normalize(td.innerText || td.textContent || '');
                if (soDenNorm && tdNorm === soDenNorm) {
                    const direct = bestClickableWithin(td);
                    if (direct) {
                        consider(direct, idx, td);
                    } else {
                        consider(td, idx, td);
                    }
                    return;
                }
                if (clickables.length) {
                    clickables.forEach((el) => consider(el, idx, td));
                } else {
                    consider(td, idx, td);
                }
            });

            if (!best || bestScore < 2) return '';
            best.setAttribute('data-stc-middle-open-target', token);
            return token;
        }
    """
    try:
        row_handle = await row_loc.element_handle(timeout=1800)
        if row_handle is None:
            return None, "detail target row handle unavailable"
        marked = await row_handle.evaluate(js, [title_text, symbol_text, so_den_text, token])
    except Exception as exc:
        return None, f"mark detail target failed: {exc}"
    if not marked:
        return None, "no detail clickable target"

    locator = row_loc.locator(f"[data-stc-middle-open-target='{marked}']").first
    last_exc = ""
    for attempt in range(1, 4):
        try:
            if await locator.count() <= 0:
                return None, "detail target disappeared"
            try:
                await row_loc.evaluate(
                    """
                    (row) => {
                        try {
                            row.scrollIntoView({ block: 'center', inline: 'nearest', behavior: 'auto' });
                        } catch (e) {}
                    }
                    """
                )
            except Exception:
                pass
            try:
                await locator.evaluate(
                    """
                    (el) => {
                        const row = el.closest('tr');
                        if (row) {
                            try {
                                row.scrollIntoView({ block: 'center', inline: 'nearest', behavior: 'auto' });
                            } catch (e) {}
                        }
                        try {
                            el.scrollIntoView({ block: 'center', inline: 'nearest', behavior: 'auto' });
                        } catch (e) {}
                    }
                    """
                )
            except Exception:
                pass
            await asyncio.sleep(0.08 * attempt)
            box = await locator.bounding_box()
            if box and box.get("width", 0) > 2 and box.get("height", 0) > 2:
                return locator, ""
            last_exc = "detail target bounding_box unavailable after scroll"
        except Exception as exc:
            last_exc = str(exc)
    return None, last_exc or "detail target visibility check failed"


async def _open_new_portal_detail_tab(
    row_loc, actual_page: Page, row: dict
) -> tuple[Optional[Page], str]:
    if not bool(getattr(builtins, "stc_browser_headless", False)):
        return None, "background tab open disabled in visible browser mode"
    target, prep_err = await _locate_new_portal_detail_target(row_loc, row, "middle-open")
    if target is None:
        return None, prep_err

    new_page = None
    last_click_err = ""
    for click_mode in ("locator-middle",):
        wait_task = asyncio.create_task(actual_page.context.wait_for_event("page", timeout=3500))
        try:
            await target.click(button="middle", force=True, timeout=1800)
            new_page = await wait_task
            break
        except Exception as exc:
            last_click_err = f"{click_mode}: {exc}"
            if not wait_task.done():
                wait_task.cancel()
            try:
                target, prep_err = await _locate_new_portal_detail_target(
                    row_loc, row, "middle-open-retry"
                )
                if target is None:
                    last_click_err = prep_err or last_click_err
                    break
            except Exception:
                pass
    if new_page is None:
        return None, f"middle-click did not open tab: {last_click_err}"

    try:
        await new_page.wait_for_load_state("domcontentloaded", timeout=10000)
    except Exception:
        pass
    await asyncio.sleep(0.4)
    return new_page, ""


async def _click_new_portal_detail_inline(row_loc, row: dict) -> tuple[bool, str]:
    target, prep_err = await _locate_new_portal_detail_target(row_loc, row, "inline-open")
    if target is None:
        return False, prep_err
    last_click_err = ""
    for click_mode in ("locator-left", "locator-js"):
        try:
            if click_mode == "locator-left":
                await target.click(button="left", force=True, timeout=1800)
            else:
                await target.evaluate(
                    """
                    (el) => {
                        if (typeof el.click === 'function') {
                            el.click();
                            return true;
                        }
                        const ev = new MouseEvent('click', {
                            bubbles: true,
                            cancelable: true,
                            view: window,
                            button: 0,
                            buttons: 1,
                            detail: 1,
                        });
                        return el.dispatchEvent(ev);
                    }
                    """
                )
            return True, click_mode
        except Exception as exc:
            last_click_err = f"{click_mode}: {exc}"
            try:
                target, prep_err = await _locate_new_portal_detail_target(
                    row_loc, row, "inline-open-retry"
                )
                if target is None:
                    last_click_err = prep_err or last_click_err
                    break
            except Exception:
                pass
    return False, last_click_err or "inline detail click failed"


async def _prefetch_new_portal_detail_payload(
    *,
    actual_page: Page,
    data_frame,
    row: dict,
    collector: Optional[CollectionBehaviorBot] = None,
    portal_info: Optional[dict] = None,
    table_sel: str = "#dt_basic",
) -> tuple[Optional[dict], str]:
    if _portal_download_strategy(portal_info) != "new_portal":
        return None, "prefetch only enabled for new portal"
    if not _browser_alive(actual_page):
        return None, "browser/page closed before prefetch"

    search_applied = False
    toolbar_lookup_blocked = False
    try:
        await _kill_zombie_popups(data_frame)
    except Exception:
        pass

    row_loc = None
    try:
        row_loc = await _portal_pick_visible_row_by_scrape_hint(
            data_frame,
            row,
            table_sel=table_sel,
            log_prefix="[ParallelPrefetch][VisibleRow]",
        )
    except Exception as exc:
        logger.warning("[ParallelPrefetch] visible-row direct failed: %s", exc)

    if row_loc is None:
        try:
            await _clear_search(data_frame, table_sel=table_sel)
        except Exception:
            pass
    else:
        search_applied = False

    if row_loc is None:
        try:
            row_loc, search_applied, toolbar_lookup_blocked = await _portal_toolbar_find_row(
                data_frame,
                row,
                table_sel=table_sel,
                collector=collector,
                toolbar_fields=_download_toolbar_fields_for_row(row),
            )
        except Exception as exc:
            logger.warning("[ParallelPrefetch] toolbar locate failed: %s", exc)
            row_loc, search_applied, toolbar_lookup_blocked = None, False, False

    if toolbar_lookup_blocked:
        return None, "strict so_den field lock failed"

    if row_loc is None:
        row_loc, search_applied = await _fuzzy_find_row_robust(
            data_frame,
            row.get("so_ky_hieu_col", ""),
            so_den=row.get("so_den", ""),
            trich_yeu=row.get("trich_yeu_col", ""),
            agency=row.get("don_vi_ban_hanh_col", ""),
            trid=row.get("tridrecord", ""),
            flyid=row.get("flyid", ""),
            raw_row_order=None,
            page_row_index=None,
            table_sel=table_sel,
            collector=collector,
            allow_search_trigger=False,
        )
    if row_loc is None:
        try:
            if search_applied:
                await _clear_search(data_frame, table_sel=table_sel)
        except Exception:
            pass
        return None, "prefetch row lookup miss"

    detail_page = None
    try:
        detail_page, open_err = await _open_new_portal_detail_tab(row_loc, actual_page, row)
        if detail_page is None or not _browser_alive(detail_page):
            return None, open_err or "middle-click prefetch failed"
        popup_scope = await _resolve_detail_scope(detail_page)
        stable_ok, stable_msg = await _stabilize_prefetched_detail_tab(
            popup_scope,
            detail_page,
            row=row,
            allow_match_guard=True,
        )
        if not stable_ok:
            await _close_prefetched_detail_payload({"detail_page": detail_page})
            return None, stable_msg
        popup_scope = await _resolve_detail_scope(detail_page)
        matched, match_msg = await _popup_matches_row(
            popup_scope,
            row,
            actual_page=detail_page,
            download_strategy="new_portal",
        )
        if not matched:
            await _close_prefetched_detail_payload({"detail_page": detail_page})
            return None, f"prefetch popup mismatch: {match_msg}"
        return {
            "detail_page": detail_page,
            "popup_scope": popup_scope,
            "prefetch_key": _parallel_prefetch_row_key(row),
            "prefetch_source": "parallel_soden_middle_click",
            "prefetch_opened_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "prefetch_ready_mode": stable_msg,
            "prefetch_ready_timeout_ms": _parallel_prefetch_ready_timeout_ms(),
        }, ""
    finally:
        try:
            if search_applied:
                await _clear_search(data_frame, table_sel=table_sel)
        except Exception:
            pass


async def _prime_new_portal_prefetch_queue(
    *,
    actual_page: Page,
    data_frame,
    rows: list[dict],
    start_index: int,
    cache: dict[str, dict],
    collector: Optional[CollectionBehaviorBot] = None,
    portal_info: Optional[dict] = None,
    target_tabs: int = 1,
) -> None:
    if target_tabs <= 1 or _portal_download_strategy(portal_info) != "new_portal":
        return
    active_keys: list[str] = []
    for key, payload in list((cache or {}).items()):
        page = payload.get("detail_page") if isinstance(payload, dict) else None
        if page is not None and _browser_alive(page):
            active_keys.append(key)
        else:
            cache.pop(key, None)
    if len(active_keys) >= target_tabs:
        return

    rules = _parallel_download_rules()
    stagger_ms = max(0, _safe_int(rules.get("stagger_open_ms", 250), 250))
    for probe_index in range(max(0, start_index), len(rows)):
        if len(cache) >= target_tabs:
            break
        probe_row = rows[probe_index] or {}
        if not _coerce_excel_text(probe_row.get("so_den", "")):
            continue
        cache_key = _parallel_prefetch_row_key(probe_row)
        if not cache_key or cache_key in cache:
            continue
        payload, prefetch_err = await _prefetch_new_portal_detail_payload(
            actual_page=actual_page,
            data_frame=data_frame,
            row=probe_row,
            collector=collector,
            portal_info=portal_info,
        )
        if payload is not None:
            cache[cache_key] = payload
            logger.info(
                "[ParallelPrefetch] queued key=%s so_den=%s symbol=%s open_tabs=%s/%s",
                cache_key,
                probe_row.get("so_den", ""),
                probe_row.get("so_ky_hieu_col", ""),
                len(cache),
                target_tabs,
            )
        else:
            logger.info(
                "[ParallelPrefetch] skipped key=%s so_den=%s err=%s",
                cache_key or probe_row.get("Record_ID", ""),
                probe_row.get("so_den", ""),
                prefetch_err,
            )
        if stagger_ms > 0:
            await asyncio.sleep(stagger_ms / 1000.0)


def _sha256_file(path: str) -> str:
    """TÃƒÂ­nh checksum Ã„â€˜Ã¡Â»Æ’ audit file Ã„â€˜ÃƒÂ£ tÃ¡ÂºÂ£i."""
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def _read_json_file(path: str) -> dict:
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _resolve_real_python_executable(gui: bool = False) -> str:
    """Prefer the active venv interpreter first, then fall back to the base interpreter."""
    candidates: list[str] = []
    current_exec = str(sys.executable or "").strip()
    base_exec = str(getattr(sys, "_base_executable", "") or "").strip()
    for candidate in (current_exec, base_exec):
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


def _safe_remove_file(path: str) -> bool:
    """XÃƒÂ³a file nhÃ†Â°ng khÃƒÂ´ng lÃƒÂ m vÃ¡Â»Â¡ reset nÃ¡ÂºÂ¿u file Ã„â€˜ang bÃ¡Â»â€¹ khÃƒÂ³a."""
    try:
        if os.path.exists(path):
            os.remove(path)
        return True
    except Exception as e:
        logger.warning(f"[Reset] Could not delete file {path}: {e}")
        return False


def _safe_remove_tree(path: str) -> bool:
    """
    XÃƒÂ³a thÃ†Â° mÃ¡Â»Â¥c theo kiÃ¡Â»Æ’u best-effort.

    NÃ¡ÂºÂ¿u cÃƒÂ³ file/dir bÃ¡Â»â€¹ khÃƒÂ³a, hÃƒÂ m sÃ¡ÂºÂ½ skip phÃ¡ÂºÂ§n Ã„â€˜ÃƒÂ³ thay vÃƒÂ¬ raise Ã„â€˜Ã¡Â»Æ’ reset vÃ¡ÂºÂ«n
    hoÃƒÂ n tÃ¡ÂºÂ¥t phÃ¡ÂºÂ§n cÃƒÂ²n lÃ¡ÂºÂ¡i.
    """
    if not os.path.exists(path):
        return True

    ok = True
    for root, dirs, files in os.walk(path, topdown=False):
        for name in files:
            file_path = os.path.join(root, name)
            try:
                os.remove(file_path)
            except Exception as e:
                ok = False
                logger.warning(f"[Reset] Could not delete file {file_path}: {e}")
        for name in dirs:
            dir_path = os.path.join(root, name)
            try:
                os.rmdir(dir_path)
            except Exception:
                ok = False

    try:
        os.rmdir(path)
    except Exception as e:
        ok = False
        logger.warning(f"[Reset] Could not delete folder {path}: {e}")

    return ok


def _write_json_file(path: str, payload: dict) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


def _write_runtime_handoff(
    *,
    script_dir: str,
    checkpoint_file: str,
    state: Optional[dict],
    session_status: str,
    session_detail: str,
    portal_info: Optional[dict],
    excel_path: Optional[str],
    output_dir: Optional[str],
    task_log_path: Optional[str],
    dl_count: int = 0,
    err_count: int = 0,
    skip_count: int = 0,
) -> Optional[str]:
    """Persist a concise runtime handoff so another model/run can resume with context."""
    try:
        state = state if isinstance(state, dict) else {}
        stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        portal_name = str((portal_info or {}).get("name", "") or "")
        portal_url = str((portal_info or {}).get("url", "") or "")
        handoff_path = os.path.join(script_dir, "HANDOFF_LATEST.md")
        lines = [
            f"# Runtime Handoff - {stamp}",
            "",
            "## Summary",
            f"- status: `{session_status or 'unknown'}`",
            f"- detail: {session_detail or '(empty)'}",
            f"- portal: `{portal_name or 'unknown'}`",
            f"- portal_url: `{portal_url or 'unknown'}`",
            "",
            "## Progress",
            f"- last_stage: `{state.get('last_stage', '')}`",
            f"- download_cursor: `{state.get('download_cursor', '')}` / `{state.get('download_total', '')}`",
            f"- current_record_id: `{state.get('current_record_id', '')}`",
            f"- current_symbol: `{state.get('current_symbol', '')}`",
            f"- current_tridrecord: `{state.get('current_tridrecord', '')}`",
            f"- last_success_record_id: `{state.get('last_success_record_id', '')}`",
            f"- last_success_symbol: `{state.get('last_success_symbol', '')}`",
            "",
            "## Error Snapshot",
            f"- last_error: {state.get('last_error', '') or session_detail or '(none)'}",
            f"- last_error_time: `{state.get('last_error_time', '')}`",
            "",
            "## Counters",
            f"- download_ok: `{dl_count}`",
            f"- download_error: `{err_count}`",
            f"- download_skip: `{skip_count}`",
            "",
            "## Paths",
            f"- checkpoint: `{checkpoint_file or ''}`",
            f"- excel: `{excel_path or ''}`",
            f"- output_dir: `{output_dir or ''}`",
            f"- task_log: `{task_log_path or ''}`",
            "",
            "## Resume Note",
            "- Resume from the checkpoint above and inspect the latest runtime log before continuing if the status is not `done`.",
            "- Keep this file updated on every stop so another model can continue without losing progress.",
            "",
        ]
        with open(handoff_path, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))
        logger.info("[Handoff] Wrote runtime handoff: %s", handoff_path)
        return handoff_path
    except Exception as exc:
        logger.warning("[Handoff] Could not write runtime handoff: %s", exc)
        return None


def _download_manifest_path(folder: str) -> str:
    return os.path.join(folder, "_download_manifest.json")


def _pending_resolution_root(final_dir: str, year_tag: str) -> str:
    return os.path.join(final_dir, "pending_resolution", year_tag)


def _pending_resolution_queue_path(final_dir: str, year_tag: str) -> str:
    return os.path.join(_pending_resolution_root(final_dir, year_tag), "pending_resolution_queue.json")


_PENDING_AUTO_RETRY_REASONS = {
    "download_retry",
    "missing_physical_file",
    "missing_source_after_download",
    "network_retry",
    "peer_rebuild_required",
    "popup_mismatch",
    "row_resolve_retry",
    "transient_download_failure",
}

_PENDING_PRIORITY_BY_REASON = {
    "agency_unresolved": 1,
    "download_retry": 3,
    "missing_physical_file": 4,
    "missing_source_after_download": 4,
    "network_retry": 5,
    "peer_rebuild_required": 5,
    "popup_mismatch": 4,
    "row_resolve_retry": 4,
    "transient_download_failure": 2,
}


def _read_pending_resolution_queue(final_dir: str, year_tag: str) -> list[dict]:
    payload = _read_json_file(_pending_resolution_queue_path(final_dir, year_tag))
    rows = payload.get("items", [])
    return list(rows) if isinstance(rows, list) else []


def _pending_reason_key(raw_reason: object) -> str:
    return str(raw_reason or "").strip() or "unknown"


def _pending_retry_reason_from_error(error_text: object) -> str:
    text = _normalize_soft_compare(str(error_text or ""))
    if not text:
        return "transient_download_failure"
    if "popupmismatch" in text:
        return "popup_mismatch"
    if any(
        marker in text
        for marker in (
            "chromewebdata",
            "errnetworkiosuspended",
            "networkiosuspended",
            "network",
            "connectionreset",
            "connectionaborted",
            "connectionclosed",
            "timeout",
            "timedout",
            "detached frame",
            "staledatatablescope",
        )
    ):
        return "network_retry"
    if any(
        marker in text
        for marker in (
            "missing source after download",
            "download source missing before final move",
            "file_missing",
            "missingphysicalfile",
        )
    ):
        return "missing_source_after_download"
    if any(
        marker in text
        for marker in (
            "allfallbacklayersfailed",
            "rowresolvefailed",
            "row-resolve failed",
            "fuzzyfind",
            "portalsearch",
            "could not find the row",
            "khong tim thay dong",
            "không tìm thấy dòng",
            "thiếu cặp định danh",
            "thieu cap dinh danh",
        )
    ):
        return "row_resolve_retry"
    if any(
        marker in text
        for marker in (
            "browser did not emit a download",
            "could not find the download button",
            "no new-portal attachment",
            "archive download blocked",
            "bundle fallback disabled",
            "silent click timeout",
        )
    ):
        return "download_retry"
    return "transient_download_failure"


def _pending_snapshot_value(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return value
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        if not math.isfinite(value):
            return ""
        return value
    if isinstance(value, str):
        return value
    if isinstance(value, dict):
        return {str(key): _pending_snapshot_value(val) for key, val in value.items()}
    if isinstance(value, (list, tuple, set)):
        return [_pending_snapshot_value(item) for item in value]
    if hasattr(value, "isoformat"):
        try:
            return value.isoformat()
        except Exception:
            pass
    return _coerce_excel_text(value)


def _pending_snapshot_row(row: Optional[dict]) -> dict:
    if not isinstance(row, dict):
        return {}
    snapshot = {str(key): _pending_snapshot_value(value) for key, value in row.items() if str(key or "").strip()}
    return _sync_excel_row_fields(snapshot)


def _pending_entry_row(entry: Optional[dict]) -> dict:
    if not isinstance(entry, dict):
        return {}
    snapshot = entry.get("row_snapshot", {})
    if not isinstance(snapshot, dict) or not snapshot:
        return {}
    row = _sync_excel_row_fields(dict(snapshot))
    _merge_row_bot_metadata(
        row,
        pending_queue_reason=_pending_reason_key(entry.get("reason", "")),
        pending_queue_updated_at=str(entry.get("updated_at", "") or ""),
        pending_queue_created_at=str(entry.get("created_at", "") or ""),
        pending_queue_attempt_count=int(entry.get("attempt_count", 0) or 0),
        pending_queue_path=str(entry.get("queue_path", "") or ""),
    )
    return row


def _pending_entry_for_row(final_dir: str, year_tag: str, row: dict) -> Optional[dict]:
    restore_key = _download_restore_key(row)
    if not restore_key:
        return None
    for existing in _read_pending_resolution_queue(final_dir, year_tag):
        if str(existing.get("restore_key", "") or "") == restore_key:
            return existing
    return None


def _pending_entry_priority(entry: Optional[dict]) -> int:
    reason = _pending_reason_key((entry or {}).get("reason", ""))
    return int(_PENDING_PRIORITY_BY_REASON.get(reason, 0) or 0)


def _pending_entry_force_redownload(entry: Optional[dict], *, current_artifact_path: str = "") -> bool:
    if not isinstance(entry, dict):
        return False
    reason = _pending_reason_key(entry.get("reason", ""))
    if reason not in _PENDING_AUTO_RETRY_REASONS:
        return False
    if current_artifact_path and os.path.exists(current_artifact_path):
        return False
    source_path = os.path.abspath(str(entry.get("source_path", "") or "").strip()) if entry.get("source_path") else ""
    if source_path and os.path.exists(source_path):
        return False
    return True


def _load_pending_queue_bootstrap(final_dir: str, year_tag: str) -> dict:
    entries = _read_pending_resolution_queue(final_dir, year_tag)
    pending_rows: list[dict] = []
    record_ids: set[str] = set()
    symbols: set[str] = set()
    signatures: set[str] = set()
    portal_ids: set[str] = set()
    business_keys: set[tuple[str, str]] = set()
    priority_by_key: dict[str, int] = {}
    reason_counts: dict[str, int] = {}

    for entry in entries:
        reason = _pending_reason_key(entry.get("reason", ""))
        reason_counts[reason] = int(reason_counts.get(reason, 0) or 0) + 1
        row = _pending_entry_row(entry)
        if not row:
            continue
        pending_rows.append(row)
        record_id = str(row.get("Record_ID", "") or "").strip()
        if record_id:
            record_ids.add(record_id)
        symbol_key = _normalize(str(row.get("so_ky_hieu_col", "") or ""))
        if symbol_key:
            symbols.add(symbol_key)
        signature = _existing_excel_skip_signature(row)
        if signature:
            signatures.add(signature)
        portal_identity = _row_portal_identity(row)
        if portal_identity:
            portal_ids.add(portal_identity)
        key_so_den = _normalize(str(row.get("so_den", "") or ""))
        key_symbol = _normalize(str(row.get("so_ky_hieu_col", "") or ""))
        if key_so_den and key_symbol:
            business_keys.add((key_so_den, key_symbol))
        merge_key = _row_merge_identity_key(row)
        if merge_key:
            priority_by_key[merge_key] = max(
                int(priority_by_key.get(merge_key, 0) or 0),
                _pending_entry_priority(entry),
            )

    retry_count = sum(
        count
        for reason, count in reason_counts.items()
        if reason in _PENDING_AUTO_RETRY_REASONS
    )
    return {
        "rows": pending_rows,
        "record_ids": record_ids,
        "symbols": symbols,
        "signatures": signatures,
        "portal_ids": portal_ids,
        "business_keys": business_keys,
        "priority_by_key": priority_by_key,
        "queue_count": len(entries),
        "retry_count": retry_count,
        "resolution_count": int(reason_counts.get("agency_unresolved", 0) or 0),
        "reason_counts": reason_counts,
    }


def _pending_force_include_row(row: dict, pending_bootstrap: Optional[dict]) -> bool:
    if not isinstance(row, dict) or not isinstance(pending_bootstrap, dict):
        return False
    record_id = str(row.get("Record_ID", "") or "").strip()
    if record_id and record_id in pending_bootstrap.get("record_ids", set()):
        return True
    symbol_key = _normalize(str(row.get("so_ky_hieu_col", "") or ""))
    if symbol_key and symbol_key in pending_bootstrap.get("symbols", set()):
        return True
    signature = _existing_excel_skip_signature(row)
    if signature and signature in pending_bootstrap.get("signatures", set()):
        return True
    portal_identity = _row_portal_identity(row)
    if portal_identity and portal_identity in pending_bootstrap.get("portal_ids", set()):
        return True
    key_so_den = _normalize(str(row.get("so_den", "") or ""))
    if key_so_den and symbol_key and (key_so_den, symbol_key) in pending_bootstrap.get("business_keys", set()):
        return True
    return False


def _queue_pending_retry_state(
    final_dir: str,
    year_tag: str,
    row: dict,
    *,
    reason: str,
    error_text: object = "",
    source_path: str = "",
    manifest_path: str = "",
    target_path: str = "",
    extra: Optional[dict] = None,
) -> str:
    reason_key = _pending_reason_key(reason)
    retry_stage = _classify_retry_stage(str(error_text or ""), "TransientError") if error_text else ""
    payload_extra = {
        "queue_reason": reason_key,
        "row_snapshot": _pending_snapshot_row(row),
        "retry_stage": retry_stage,
        "retryable": reason_key in _PENDING_AUTO_RETRY_REASONS,
        "increment_attempt": reason_key in _PENDING_AUTO_RETRY_REASONS,
        "last_error": str(error_text or ""),
    }
    if target_path:
        payload_extra["target_path"] = os.path.abspath(target_path)
    if extra:
        payload_extra.update(extra)
    queue_path = _sync_pending_resolution_state(
        final_dir,
        year_tag,
        row,
        pending_required=True,
        reason=reason_key,
        source_path=source_path,
        manifest_path=manifest_path,
        target_path=target_path,
        extra=payload_extra,
    )
    _merge_row_bot_metadata(
        row,
        pending_queue_reason=reason_key,
        pending_queue_path=queue_path,
        pending_queue_retry_stage=retry_stage,
        pending_queue_last_error=str(error_text or ""),
        pending_queue_updated_at=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    )
    return queue_path


def _write_pending_resolution_queue(final_dir: str, year_tag: str, rows: list[dict]) -> str:
    queue_path = _pending_resolution_queue_path(final_dir, year_tag)
    reason_counts: dict[str, int] = {}
    for row in rows:
        reason = _pending_reason_key((row or {}).get("reason", ""))
        reason_counts[reason] = int(reason_counts.get(reason, 0) or 0) + 1
    payload = {
        "year_tag": year_tag,
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "item_count": len(rows),
        "reason_counts": reason_counts,
        "items": rows,
    }
    _write_json_file(queue_path, payload)
    return queue_path


def _upsert_pending_resolution_entry(
    final_dir: str,
    year_tag: str,
    row: dict,
    *,
    reason: str,
    source_path: str = "",
    manifest_path: str = "",
    target_path: str = "",
    extra: Optional[dict] = None,
) -> str:
    restore_key = _download_restore_key(row)
    signature = _download_signature(row)
    now_text = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    rows = _read_pending_resolution_queue(final_dir, year_tag)
    extra = dict(extra or {})
    increment_attempt = bool(extra.pop("increment_attempt", False))
    entry = {
        "restore_key": restore_key,
        "signature": signature,
        "record_id": row.get("Record_ID", ""),
        "so_den": row.get("so_den", ""),
        "so_ky_hieu": row.get("so_ky_hieu_col", ""),
        "trich_yeu": row.get("trich_yeu_col", ""),
        "agency_raw": _row_raw_agency_name(row),
        "agency_resolved": _row_resolved_download_agency_name(row),
        "reason": reason,
        "source_path": os.path.abspath(source_path) if source_path else "",
        "manifest_path": os.path.abspath(manifest_path) if manifest_path else "",
        "target_path": os.path.abspath(target_path) if target_path else "",
        "updated_at": now_text,
        "queue_path": _pending_resolution_queue_path(final_dir, year_tag),
        "row_merge_key": _row_merge_identity_key(row),
        "portal_identity": _row_portal_identity(row),
        "row_snapshot": _pending_snapshot_row(row),
        "attempt_count": 0,
    }
    if extra:
        entry.update(extra)

    updated = False
    for index, existing in enumerate(rows):
        if str(existing.get("restore_key", "") or "") == restore_key:
            created_at = str(existing.get("created_at", "") or "").strip() or now_text
            entry["created_at"] = created_at
            previous_attempt_count = int(existing.get("attempt_count", 0) or 0)
            entry["attempt_count"] = previous_attempt_count + 1 if increment_attempt else previous_attempt_count
            if "row_snapshot" not in entry and isinstance(existing.get("row_snapshot"), dict):
                entry["row_snapshot"] = existing.get("row_snapshot", {})
            rows[index] = entry
            updated = True
            break
    if not updated:
        entry["created_at"] = now_text
        entry["attempt_count"] = 1 if increment_attempt else int(entry.get("attempt_count", 0) or 0)
        rows.append(entry)

    _write_pending_resolution_queue(final_dir, year_tag, rows)
    return _pending_resolution_queue_path(final_dir, year_tag)


def _remove_pending_resolution_entry(
    final_dir: str,
    year_tag: str,
    row: dict,
    *,
    source_path: str = "",
    final_path: str = "",
) -> str:
    restore_key = _download_restore_key(row)
    source_abs = os.path.abspath(source_path) if source_path else ""
    final_abs = os.path.abspath(final_path) if final_path else ""
    rows = _read_pending_resolution_queue(final_dir, year_tag)
    filtered: list[dict] = []
    for existing in rows:
        existing_key = str(existing.get("restore_key", "") or "")
        existing_source = os.path.abspath(str(existing.get("source_path", "") or "")) if existing.get("source_path") else ""
        if existing_key != restore_key:
            filtered.append(existing)
            continue
        if source_abs and existing_source and existing_source != source_abs:
            filtered.append(existing)
            continue
    return _write_pending_resolution_queue(final_dir, year_tag, filtered)


def _restore_pending_resolution_candidate(
    final_dir: str,
    year_tag: str,
    row: dict,
    final_path: str,
) -> tuple[bool, Optional[str], Optional[str]]:
    if not final_path:
        return False, None, None
    restore_key = _download_restore_key(row)
    rows = _read_pending_resolution_queue(final_dir, year_tag)
    target_entry: Optional[dict] = None
    for existing in rows:
        if str(existing.get("restore_key", "") or "") == restore_key:
            target_entry = existing
            break
    if not target_entry:
        return False, None, None

    source_path = os.path.abspath(str(target_entry.get("source_path", "") or "").strip()) if target_entry.get("source_path") else ""
    manifest_path = os.path.abspath(str(target_entry.get("manifest_path", "") or "").strip()) if target_entry.get("manifest_path") else ""
    if not source_path or not os.path.exists(source_path):
        _remove_pending_resolution_entry(final_dir, year_tag, row, source_path=source_path)
        return False, None, "Pending source missing; queue entry was pruned."

    final_abs = os.path.abspath(final_path)
    if source_path == final_abs:
        return True, final_abs, "Pending source already points to the current file."

    os.makedirs(os.path.dirname(final_abs), exist_ok=True)
    shutil.move(source_path, final_abs)
    if manifest_path and os.path.exists(manifest_path):
        try:
            os.remove(manifest_path)
        except Exception:
            pass
    _prune_empty_parent_dirs(os.path.dirname(source_path), os.path.join(final_dir, year_tag))
    _remove_pending_resolution_entry(final_dir, year_tag, row, source_path=source_path)
    return True, final_abs, "Da restore file tu pending resolution queue."


def _sync_pending_resolution_state(
    final_dir: str,
    year_tag: str,
    row: dict,
    *,
    pending_required: bool,
    reason: str = "agency_unresolved",
    source_path: str = "",
    manifest_path: str = "",
    target_path: str = "",
    extra: Optional[dict] = None,
) -> str:
    if pending_required:
        return _upsert_pending_resolution_entry(
            final_dir,
            year_tag,
            row,
            reason=reason,
            source_path=source_path,
            manifest_path=manifest_path,
            target_path=target_path,
            extra=extra,
        )
    return _remove_pending_resolution_entry(
        final_dir,
        year_tag,
        row,
        source_path=source_path,
        final_path=target_path,
    )


def _path_too_long(path: str, limit: int = 240) -> bool:
    """GiÃ¡Â»â€ºi hÃ¡ÂºÂ¡n an toÃƒÂ n cho Windows path Ã„â€˜Ã¡Â»Æ’ trÃƒÂ¡nh `Path too long`."""
    return len(os.path.abspath(path)) >= limit


def _path_safe_file_base(folder: str, base: str, ext: str, *, limit: int = 240) -> str:
    """
    Keep the file name as long as the current folder path safely allows while
    preserving the important trailing sections such as title and issuing agency.
    """
    ext = ext or ".pdf"
    base_text = _safe_filename(os.path.splitext(str(base or ""))[0], max_len=220)
    folder_abs = os.path.abspath(folder or ".")
    budget = max(8, min(220, limit - len(folder_abs) - 1 - len(ext) - 8))
    if len(base_text) <= budget:
        return base_text or "document"
    sep = "_" if "_" in base_text else "-"
    parts = [part.strip(" ._-") for part in base_text.split(sep) if part.strip(" ._-")]
    if sep == "_" and len(parts) >= 3:
        prefix = parts[0]
        agency = parts[-1]
        title = sep.join(parts[1:-1]).strip(" ._-")
        available = budget - len(prefix) - 2
        if available >= 12:
            agency_budget = min(len(agency), max(4, available // 3)) if agency else 0
            agency_piece = (
                _safe_filename(agency, max_len=agency_budget).strip(" ._-") if agency_budget else ""
            )
            title_budget = max(8, available - (len(agency_piece) + (1 if agency_piece else 0)))
            title_piece = _safe_filename(title, max_len=title_budget).strip(" ._-")
            candidate = sep.join(piece for piece in (prefix, title_piece, agency_piece) if piece)
            if len(candidate) <= budget:
                return candidate or "document"
        if available >= 8:
            title_piece = _safe_filename(title, max_len=available).strip(" ._-")
            candidate = sep.join(piece for piece in (prefix, title_piece) if piece)
            if len(candidate) <= budget:
                return candidate or "document"
    if sep == "_" and len(parts) >= 2:
        prefix = parts[0]
        title = sep.join(parts[1:]).strip(" ._-")
        available = budget - len(prefix) - 1
        if available >= 8:
            title_piece = _safe_filename(title, max_len=available).strip(" ._-")
            candidate = sep.join(piece for piece in (prefix, title_piece) if piece)
            if len(candidate) <= budget:
                return candidate or "document"
    if len(parts) >= 3:
        prefix = parts[0]
        tail = sep.join(parts[-2:])
        middle = sep.join(parts[1:-2])
        middle_budget = budget - len(prefix) - len(tail) - 2
        if middle_budget >= 8:
            middle = _safe_filename(middle, max_len=middle_budget).strip(" ._-")
            candidate = f"{prefix}{sep}{middle}{sep}{tail}".strip(" ._-")
            if len(candidate) <= budget:
                return candidate or "document"
        tail_budget = max(4, budget - len(prefix) - 1)
        tail = _safe_filename(tail, max_len=tail_budget).strip(" ._-")
        return f"{prefix}{sep}{tail}".strip(" ._-")[:budget] or "document"
    return base_text[:budget].strip(" ._-") or "document"


def _quarantine_root(final_dir: str, year_tag: str) -> str:
    return os.path.join(final_dir, year_tag, "__quarantine")


def _quarantine_folder(final_dir: str, year_tag: str, reason: str, row: dict) -> str:
    reason_slug = _safe_filename(reason, max_len=40) or "unknown"
    row_slug = _compose_name(
        row.get("so_ky_hieu_col", ""),
        row.get("so_den", ""),
        _record_day_month(row.get("Record_ID", "")),
        max_len=90,
    )
    return os.path.join(_quarantine_root(final_dir, year_tag), reason_slug, row_slug)


def _quarantine_file_base(row: dict) -> str:
    return _compose_name(
        row.get("so_ky_hieu_col", ""),
        row.get("so_den", ""),
        _record_day_month(row.get("Record_ID", "")),
        max_len=120,
    )


def _write_quarantine_record(
    quarantine_dir: str,
    row: dict,
    reason: str,
    source_path: Optional[str] = None,
    target_path: Optional[str] = None,
    extra: Optional[dict] = None,
) -> str:
    os.makedirs(quarantine_dir, exist_ok=True)
    payload = {
        "signature": _download_signature(row),
        "restore_key": _download_restore_key(row),
        "reason": reason,
        "record_id": row.get("Record_ID", ""),
        "so_den": row.get("so_den", ""),
        "so_ky_hieu": row.get("so_ky_hieu_col", ""),
        "trich_yeu": row.get("trich_yeu_col", ""),
        "agency": _manifest_agency_name(row),
        "source_path": os.path.abspath(source_path) if source_path else "",
        "target_path": os.path.abspath(target_path) if target_path else "",
        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    if extra:
        payload.update(extra)
    manifest_path = _download_manifest_path(quarantine_dir)
    _write_json_file(manifest_path, payload)
    return manifest_path


def _find_quarantine_candidate(
    final_dir: str, year_tag: str, signature: str, restore_key: str
) -> tuple[Optional[str], Optional[str], dict]:
    root = _quarantine_root(final_dir, year_tag)
    if not os.path.exists(root):
        return None, None, {}

    for manifest_path in glob.glob(
        os.path.join(root, "**", "_download_manifest.json"), recursive=True
    ):
        data = _read_json_file(manifest_path)
        if data.get("signature") != signature and data.get("restore_key") != restore_key:
            continue
        saved_filename = data.get("saved_filename") or ""
        file_path = data.get("file_path") or (
            os.path.join(os.path.dirname(manifest_path), saved_filename) if saved_filename else ""
        )
        if file_path and os.path.exists(file_path):
            return manifest_path, file_path, data
    return None, None, {}


def _restore_quarantine_candidate(
    final_dir: str,
    year_tag: str,
    final_path: str,
    signature: str,
    row: dict,
) -> tuple[bool, Optional[str], Optional[str]]:
    """
    NÃ¡ÂºÂ¿u trong quarantine cÃƒÂ³ file Ã„â€˜ÃƒÂºng signature vÃƒÂ  final_path Ã„â€˜Ã¡Â»Â§ an toÃƒÂ n, move vÃ¡Â»Â Ã„â€˜ÃƒÂºng chÃ¡Â»â€”.
    Returns: (restored, final_path_or_none, message_or_none)
    """
    restore_key = _download_restore_key(row)
    if _path_too_long(final_path):
        return False, None, "Final path vÃ¡ÂºÂ«n quÃƒÂ¡ dÃƒÂ i, khÃƒÂ´ng restore Ã„â€˜Ã†Â°Ã¡Â»Â£c."

    manifest_path, src_path, data = _find_quarantine_candidate(
        final_dir, year_tag, signature, restore_key
    )
    if not manifest_path or not src_path:
        return False, None, None

    if os.path.abspath(src_path) == os.path.abspath(final_path):
        return True, final_path, "Quarantine file Ã„â€˜ÃƒÂ£ nÃ¡ÂºÂ±m Ã„â€˜ÃƒÂºng chÃ¡Â»â€”."

    os.makedirs(os.path.dirname(final_path), exist_ok=True)
    shutil.move(src_path, final_path)

    try:
        os.remove(manifest_path)
    except Exception:
        pass

    _write_json_file(
        _download_manifest_path(os.path.dirname(final_path)),
        {
            "signature": signature,
            "restore_key": restore_key,
            "saved_filename": os.path.basename(final_path),
            "file_path": os.path.abspath(final_path),
            "file_sha256": _sha256_file(final_path),
            "file_size_kb": round(os.path.getsize(final_path) / 1024, 1),
            "record_id": row.get("Record_ID", ""),
            "so_den": row.get("so_den", ""),
            "so_ky_hieu": row.get("so_ky_hieu_col", ""),
            "trich_yeu": row.get("trich_yeu_col", ""),
            "agency": _manifest_agency_name(row),
            "restored_from_quarantine": True,
            "restored_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "previous_quarantine_reason": data.get("reason", ""),
        },
    )

    return True, final_path, "Ã„ÂÃƒÂ£ restore file tÃ¡Â»Â« quarantine."


def _recover_missing_download_source(
    tmp_path: str,
    candidate_path: str,
    final_path: str,
    download_dir: str,
    document_folder: str,
    base: str,
    ext: str,
    wait_timeout_s: float = 4.0,
    poll_interval_s: float = 0.5,
) -> str | None:
    """
    Recover a physical source file when the remembered tmp_path no longer exists.
    """
    deadline = time.monotonic() + max(0.0, float(wait_timeout_s or 0.0))
    poll_interval = max(0.1, float(poll_interval_s or 0.5))
    search_dirs: list[str] = []
    for folder in [os.path.dirname(tmp_path or ""), document_folder, download_dir]:
        if folder and folder not in search_dirs:
            search_dirs.append(folder)

    basename_candidates = [
        os.path.basename(tmp_path or ""),
        os.path.basename(candidate_path or ""),
        os.path.basename(final_path or ""),
        f"{base}{ext}" if base and ext else "",
    ]
    basename_candidates = [name for name in basename_candidates if name]
    normalized_names = {_normalize(name) for name in basename_candidates if _normalize(name)}

    while True:
        direct_candidates: list[str] = []
        for path in [tmp_path, candidate_path, final_path]:
            if path and os.path.exists(path):
                direct_candidates.append(path)
        if direct_candidates:
            return direct_candidates[0]

        recent_hits: list[tuple[float, str]] = []
        for root_dir in search_dirs:
            if not root_dir or not os.path.isdir(root_dir):
                continue
            try:
                for root, _, files in os.walk(root_dir):
                    for filename in files:
                        if ext and not filename.lower().endswith(ext.lower()):
                            continue
                        normalized_file = _normalize(filename)
                        if normalized_names and normalized_file not in normalized_names:
                            continue
                        full_path = os.path.join(root, filename)
                        try:
                            mtime = os.path.getmtime(full_path)
                        except Exception:
                            mtime = 0.0
                        recent_hits.append((mtime, full_path))
            except Exception:
                continue
        if recent_hits:
            recent_hits.sort(key=lambda item: item[0], reverse=True)
            return recent_hits[0][1]

        if time.monotonic() >= deadline:
            break
        time.sleep(poll_interval)

    # NEW_PORTAL occasionally stores the freshly-downloaded payload in a
    # transient GUID file under temp_downloads before the remembered tmp
    # path is materialized. Prefer a very recent same-extension file over
    # crashing the whole batch.
    now_ts = time.time()
    recent_fallback_hits: list[tuple[float, str]] = []
    for root_dir in search_dirs:
        if not root_dir or not os.path.isdir(root_dir):
            continue
        try:
            for root, _, files in os.walk(root_dir):
                for filename in files:
                    if ext and not filename.lower().endswith(ext.lower()):
                        continue
                    full_path = os.path.join(root, filename)
                    try:
                        mtime = os.path.getmtime(full_path)
                        size = os.path.getsize(full_path)
                    except Exception:
                        continue
                    if size <= 0:
                        continue
                    if (now_ts - mtime) > 45.0:
                        continue
                    recent_fallback_hits.append((mtime, full_path))
        except Exception:
            continue
    if not recent_fallback_hits:
        return None
    recent_fallback_hits.sort(key=lambda item: item[0], reverse=True)
    logger.warning(
        "[MoveRecover] using freshest recent fallback source=%s age=%.2fs",
        recent_fallback_hits[0][1],
        max(0.0, now_ts - recent_fallback_hits[0][0]),
    )
    return recent_fallback_hits[0][1]


async def _popup_matches_row(
    popup_scope,
    row: dict,
    *,
    actual_page: Optional[Page] = None,
    download_strategy: str = "legacy",
) -> tuple[bool, str]:
    """Strict-but-adaptive guard for matching popup content to the target row."""
    so_den_raw = str(row.get("so_den", "")).strip()
    so_ky_hieu_raw = str(row.get("so_ky_hieu_col", "")).strip()
    agency_raw = str(row.get("don_vi_ban_hanh_col", "")).strip()
    portal_match_hint = str(row.get("_portal_match_hint", "") or "").strip()
    exact_portal_match = bool(row.get("_portal_match_exact")) or portal_match_hint in {
        "toolbar.so_den_exact",
        "toolbar.so_ky_hieu_exact",
        "visible_row.scrape_hint",
    }

    if not (so_den_raw or so_ky_hieu_raw or agency_raw):
        msg = "Popup mismatch: thiếu dữ liệu đối chiếu."
        _record_popup_guard_result(row, status="missing_business_keys", message=msg)
        return False, msg

    async def _popup_rich_text(scope) -> str:
        js = """
            (root) => {
                const textParts = [];
                const push = (value) => {
                    const text = String(value || '').replace(/\\s+/g, ' ').trim();
                    if (text) textParts.push(text);
                };
                const addNode = (node) => {
                    if (!node) return;
                    push(node.innerText || node.textContent || '');
                    for (const attr of ['value', 'title', 'placeholder', 'aria-label', 'href', 'onclick']) {
                        try { push(node.getAttribute && node.getAttribute(attr)); }
                        catch (e) {}
                    }
                };
                const start = root && root.querySelectorAll ? root : document.body;
                if (!start) return '';
                addNode(start);
                const nodes = Array.from(start.querySelectorAll(
                    'input, textarea, select, option, label, span, a, button, td, th, div, p, li, strong, b, h1, h2, h3, h4'
                )).slice(0, 600);
                for (const node of nodes) addNode(node);
                return textParts.join('\\n');
            }
        """
        try:
            if hasattr(scope, "evaluate"):
                return await scope.evaluate(js)
        except Exception:
            pass
        try:
            if hasattr(scope, "locator"):
                body = scope.locator("body").first
                if await body.count() > 0:
                    return await body.inner_text(timeout=2000)
                return await scope.inner_text(timeout=2000)
            return await scope.inner_text(timeout=2000)
        except Exception:
            return ""

    popup_text = await _popup_rich_text(popup_scope)
    if not popup_text:
        msg = "Popup mismatch: không đọc được popup text để đối chiếu cặp số đến + số ký hiệu."
        _record_popup_guard_result(
            row,
            status="popup_unreadable",
            message=msg,
            popup_text=popup_text,
        )
        return False, msg

    popup_soft = _normalize_soft_compare(popup_text)
    short_numeric_so_den = _is_short_numeric_identity(so_den_raw)
    has_so_den = bool(_normalize_soft_compare(so_den_raw)) and (
        len(_normalize(so_den_raw)) >= 3 or short_numeric_so_den
    )
    has_so_ky_hieu = bool(_normalize_soft_compare(so_ky_hieu_raw) and len(_normalize(so_ky_hieu_raw)) >= 3)
    has_agency = bool(_normalize_soft_compare(agency_raw) and len(_normalize(agency_raw)) >= 4)
    so_den_hit = has_so_den and (
        _soft_numeric_token_hit(so_den_raw, popup_text)
        if short_numeric_so_den
        else _soft_phrase_hit(so_den_raw, popup_soft)
    )
    so_ky_hieu_hit = has_so_ky_hieu and _soft_phrase_hit(so_ky_hieu_raw, popup_soft)
    agency_hit = has_agency and _soft_phrase_hit(agency_raw, popup_soft)
    ngay_den_hit = None
    popup_is_list_shell = _popup_text_looks_like_list_shell(popup_text)
    attachment_signal_count = 0
    new_portal_detail_surface = False
    list_shell_candidate_guard: Optional[dict] = None

    async def _new_portal_safe_candidate_gate() -> tuple[bool, dict]:
        nonlocal list_shell_candidate_guard
        if list_shell_candidate_guard is not None:
            return bool(list_shell_candidate_guard.get("kept_count", 0)), list_shell_candidate_guard
        if actual_page is None:
            list_shell_candidate_guard = {
                "kept_count": 0,
                "rejected_reasons": ["actual_page_missing"],
                "selected_root": {},
            }
            return False, list_shell_candidate_guard
        try:
            raw_candidates = await _collect_new_portal_attachment_candidates(
                popup_scope,
                actual_page,
                row=row,
            )
            _, list_shell_candidate_guard = _filter_new_portal_attachment_candidates_for_row(
                raw_candidates,
                row=row,
            )
        except Exception as exc:
            list_shell_candidate_guard = {
                "kept_count": 0,
                "rejected_reasons": [f"candidate_guard_error:{exc}"],
                "selected_root": {},
            }
        return bool(list_shell_candidate_guard.get("kept_count", 0)), list_shell_candidate_guard

    if download_strategy == "new_portal":
        try:
            attachment_signal_count = await _count_popup_file_candidates(
                popup_scope,
                download_strategy=download_strategy,
            )
        except Exception:
            attachment_signal_count = 0
        try:
            new_portal_detail_surface = await _new_portal_has_detail_surface(
                popup_scope,
                actual_page=actual_page,
            )
        except Exception:
            new_portal_detail_surface = False
        if popup_is_list_shell and attachment_signal_count <= 0 and not new_portal_detail_surface:
            msg = "Popup mismatch: van dang o list shell, chua vao duoc detail/download surface."
            _record_popup_guard_result(
                row,
                status="mismatch_list_shell",
                message=msg,
                popup_text=popup_text,
                so_den_hit=so_den_hit,
                so_ky_hieu_hit=so_ky_hieu_hit,
                agency_hit=agency_hit,
                ngay_den_hit=ngay_den_hit,
            )
            return False, msg

    if has_so_den and has_so_ky_hieu and so_den_hit and so_ky_hieu_hit:
        msg = "Popup match OK (so_den + so_ky_hieu)."
        _record_popup_guard_result(
            row,
            status="matched_primary",
            message=msg,
            popup_text=popup_text,
            so_den_hit=so_den_hit,
            so_ky_hieu_hit=so_ky_hieu_hit,
            agency_hit=agency_hit,
            ngay_den_hit=ngay_den_hit,
        )
        return True, msg

    if has_so_den and has_so_ky_hieu:
        if so_den_hit and not so_ky_hieu_hit and agency_hit and not (
            download_strategy == "new_portal" and popup_is_list_shell and not new_portal_detail_surface
        ):
            msg = "Popup match OK (so_den + agency; so_ky_hieu missing in popup text)."
            _record_popup_guard_result(
                row,
                status="matched_fallback_so_den",
                message=msg,
                popup_text=popup_text,
                so_den_hit=so_den_hit,
                so_ky_hieu_hit=so_ky_hieu_hit,
                agency_hit=agency_hit,
                ngay_den_hit=ngay_den_hit,
            )
            return True, msg
        if so_ky_hieu_hit and not so_den_hit and agency_hit and not (
            download_strategy == "new_portal" and popup_is_list_shell and not new_portal_detail_surface
        ):
            msg = "Popup match OK (so_ky_hieu + agency; so_den missing in popup text)."
            _record_popup_guard_result(
                row,
                status="matched_fallback_symbol",
                message=msg,
                popup_text=popup_text,
                so_den_hit=so_den_hit,
                so_ky_hieu_hit=so_ky_hieu_hit,
                agency_hit=agency_hit,
                ngay_den_hit=ngay_den_hit,
            )
            return True, msg
        if so_ky_hieu_hit and exact_portal_match:
            if (
                download_strategy == "new_portal"
                and not so_den_hit
                and not agency_hit
            ):
                safe_ok, guard_info = await _new_portal_safe_candidate_gate()
                if not safe_ok:
                    msg = (
                        "Popup mismatch: exact symbol-row fallback lacked secondary identity "
                        "and attachment candidates were not safely bound."
                    )
                    _record_popup_guard_result(
                        row,
                        status="mismatch_exact_symbol_candidate_guard",
                        message=f"{msg} rejected={guard_info.get('rejected_reasons', [])}",
                        popup_text=popup_text,
                        so_den_hit=so_den_hit,
                        so_ky_hieu_hit=so_ky_hieu_hit,
                        agency_hit=agency_hit,
                        ngay_den_hit=ngay_den_hit,
                    )
                    return False, msg
            msg = "Popup match OK (so_ky_hieu + exact portal row; agency/so_den missing in popup text)."
            _record_popup_guard_result(
                row,
                status="matched_exact_symbol_context",
                message=msg,
                popup_text=popup_text,
                so_den_hit=so_den_hit,
                so_ky_hieu_hit=so_ky_hieu_hit,
                agency_hit=agency_hit,
                ngay_den_hit=ngay_den_hit,
            )
            return True, msg
        if exact_portal_match and popup_is_list_shell and (
            attachment_signal_count > 0 or new_portal_detail_surface
        ):
            if not so_ky_hieu_hit and not agency_hit:
                msg = (
                    "Popup mismatch: exact row fallback lacks secondary identity "
                    "(so_ky_hieu/agency) while popup stayed on list shell."
                )
                _record_popup_guard_result(
                    row,
                    status="mismatch_exact_row_weak_identity",
                    message=msg,
                    popup_text=popup_text,
                    so_den_hit=so_den_hit,
                    so_ky_hieu_hit=so_ky_hieu_hit,
                    agency_hit=agency_hit,
                    ngay_den_hit=ngay_den_hit,
                )
                return False, msg
            safe_ok, guard_info = await _new_portal_safe_candidate_gate()
            if not safe_ok:
                msg = (
                    "Popup mismatch: exact portal row hit but attachment candidates did not bind "
                    "safely to the current document."
                )
                _record_popup_guard_result(
                    row,
                    status="mismatch_exact_row_candidate_guard",
                    message=f"{msg} rejected={guard_info.get('rejected_reasons', [])}",
                    popup_text=popup_text,
                    so_den_hit=so_den_hit,
                    so_ky_hieu_hit=so_ky_hieu_hit,
                    agency_hit=agency_hit,
                    ngay_den_hit=ngay_den_hit,
                )
                return False, msg
            msg = "Popup match OK (exact portal row + download controls; popup text stayed on list shell)."
            _record_popup_guard_result(
                row,
                status="matched_exact_row_download_control",
                message=msg,
                popup_text=popup_text,
                so_den_hit=so_den_hit,
                so_ky_hieu_hit=so_ky_hieu_hit,
                agency_hit=agency_hit,
                ngay_den_hit=ngay_den_hit,
            )
            return True, msg
        msg = (
            "Popup mismatch: thiếu cặp định danh chính "
            f"(so_den_hit={so_den_hit}, so_ky_hieu_hit={so_ky_hieu_hit}, "
            f"agency_hit={agency_hit}, ngay_den_hit={ngay_den_hit})."
        )
        _record_popup_guard_result(
            row,
            status="mismatch_primary_pair",
            message=msg,
            popup_text=popup_text,
            so_den_hit=so_den_hit,
            so_ky_hieu_hit=so_ky_hieu_hit,
            agency_hit=agency_hit,
            ngay_den_hit=ngay_den_hit,
        )
        return False, msg

    if has_so_den and agency_hit and so_den_hit:
        msg = "Popup match OK (so_den + agency)."
        _record_popup_guard_result(
            row,
            status="matched_secondary_so_den",
            message=msg,
            popup_text=popup_text,
            so_den_hit=so_den_hit,
            so_ky_hieu_hit=so_ky_hieu_hit,
            agency_hit=agency_hit,
            ngay_den_hit=ngay_den_hit,
        )
        return True, msg

    if has_so_ky_hieu and agency_hit and so_ky_hieu_hit:
        msg = "Popup match OK (so_ky_hieu + agency)."
        _record_popup_guard_result(
            row,
            status="matched_secondary_symbol",
            message=msg,
            popup_text=popup_text,
            so_den_hit=so_den_hit,
            so_ky_hieu_hit=so_ky_hieu_hit,
            agency_hit=agency_hit,
            ngay_den_hit=ngay_den_hit,
        )
        return True, msg

    if exact_portal_match and popup_is_list_shell and attachment_signal_count > 0:
        safe_ok, guard_info = await _new_portal_safe_candidate_gate()
        if not safe_ok:
            msg = (
                "Popup mismatch: identity text sparse and attachment candidates were not safe "
                "for the current document."
            )
            _record_popup_guard_result(
                row,
                status="mismatch_sparse_popup_candidate_guard",
                message=f"{msg} rejected={guard_info.get('rejected_reasons', [])}",
                popup_text=popup_text,
                so_den_hit=so_den_hit,
                so_ky_hieu_hit=so_ky_hieu_hit,
                agency_hit=agency_hit,
                ngay_den_hit=ngay_den_hit,
            )
            return False, msg
        msg = "Popup match OK (exact portal row + download controls; identity text is sparse in popup shell)."
        _record_popup_guard_result(
            row,
            status="matched_exact_row_sparse_popup",
            message=msg,
            popup_text=popup_text,
            so_den_hit=so_den_hit,
            so_ky_hieu_hit=so_ky_hieu_hit,
            agency_hit=agency_hit,
            ngay_den_hit=ngay_den_hit,
        )
        return True, msg

    missing_parts = []
    if not has_so_den:
        missing_parts.append("so_den")
    if not has_so_ky_hieu:
        missing_parts.append("so_ky_hieu")
    if not has_agency:
        missing_parts.append("agency")
    missing_text = ", ".join(missing_parts) if missing_parts else "unknown"
    msg = f"Popup mismatch: thiếu dữ liệu đối chiếu khả dụng ({missing_text})."
    _record_popup_guard_result(
        row,
        status="missing_identity_context",
        message=msg,
        popup_text=popup_text,
        so_den_hit=so_den_hit,
        so_ky_hieu_hit=so_ky_hieu_hit,
        agency_hit=agency_hit,
        ngay_den_hit=ngay_den_hit,
    )
    return False, msg


def _build_unique_path(folder: str, base: str, ext: str) -> str:
    """
    TÃ¡ÂºÂ§ng 5 Ã‚Â· File System Ã¢â‚¬â€ ChÃ¡Â»â€˜ng download trÃƒÂ¹ng lÃ¡ÂºÂ·p LÃ¡Â»â€ºp C.
    NÃ¡ÂºÂ¿u file Ã„â€˜ÃƒÂ£ tÃ¡Â»â€œn tÃ¡ÂºÂ¡i Ã¢â€ â€™ Ã„â€˜Ã¡Â»â€¢i tÃƒÂªn thÃƒÂªm _(1), _(2)... thay vÃƒÂ¬ ghi Ã„â€˜ÃƒÂ¨.
    """
    path = os.path.join(folder, f"{base}{ext or '.zip'}")
    counter = 1
    while os.path.exists(path):
        if (
            counter > 500
        ):  # Hard limit chÃ¡Â»â€˜ng vÃƒÂ²ng lÃ¡ÂºÂ·p vÃƒÂ´ tÃ¡ÂºÂ­n Ã¡Â»Å¸ hÃ¡Â»â€¡ thÃ¡Â»â€˜ng file
            break
        path = os.path.join(folder, f"{base}_({counter}){ext or '.zip'}")
        counter += 1
    return path


def _choose_download_capture_path(
    *,
    download_dir: str,
    raw_fname: str,
    ext: str,
    target_folder: Optional[str] = None,
    target_base: Optional[str] = None,
) -> tuple[str, str]:
    """
    Choose a physical save path for Playwright/network downloads that stays
    under the Windows path budget.

    Prefer the canonical target folder when it is safe. If that save path is
    too long, fall back to a short staging file inside `download_dir` so the
    later canonical-move step can still complete.
    """
    ext = ext or ".pdf"
    safe_fname = _safe_download_filename(raw_fname or f"download{ext}", default_ext=ext)

    if target_folder and target_base:
        os.makedirs(target_folder, exist_ok=True)
        target_base_safe = _path_safe_file_base(target_folder, target_base, ext) or "document"
        target_path = _build_unique_path(target_folder, target_base_safe, ext)
        if not _path_too_long(target_path):
            return target_path, "target"

        logger.warning(
            "[DownloadEngine] target path too long before save; switching to staging folder. "
            "target_folder=%s base=%s len=%s",
            target_folder,
            target_base_safe,
            len(os.path.abspath(target_path)),
        )

    os.makedirs(download_dir, exist_ok=True)
    staging_stem = os.path.splitext(safe_fname)[0] or "download"
    staging_base = _path_safe_file_base(download_dir, staging_stem, ext) or "download"
    staging_path = _build_unique_path(download_dir, staging_base, ext)
    if _path_too_long(staging_path):
        fallback_base = _safe_filename(staging_base, max_len=40) or "download"
        staging_path = _build_unique_path(download_dir, fallback_base, ext)
    return staging_path, "staging"


def _cleanup_suffix_duplicates(document_folder: str, base: str) -> list[str]:
    """
    Remove duplicate files with suffix pattern `_(1)`, `_(2)`... when canonical file exists.
    Example: keep `abc.pdf`, delete `abc_(1).pdf`, `abc_(2).pdf`.
    """
    if not document_folder or not base or not os.path.isdir(document_folder):
        return []

    canonical_by_ext: dict[str, str] = {}
    suffixed_by_ext: dict[str, list[str]] = {}
    suffix_pattern = re.compile(rf"^{re.escape(base)}[_\-\s]*\((\d+)\)$", flags=re.IGNORECASE)
    deleted: list[str] = []

    try:
        for name in os.listdir(document_folder):
            full = os.path.join(document_folder, name)
            if not os.path.isfile(full):
                continue
            stem, ext = os.path.splitext(name)
            ext_key = ext.lower()
            if stem == base:
                canonical_by_ext[ext_key] = full
                continue
            if suffix_pattern.match(stem):
                suffixed_by_ext.setdefault(ext_key, []).append(full)
    except Exception:
        return deleted

    for ext_key, suffixed_paths in suffixed_by_ext.items():
        canonical_path = canonical_by_ext.get(ext_key)
        if not canonical_path or not os.path.exists(canonical_path):
            continue
        for path in suffixed_paths:
            try:
                os.remove(path)
                deleted.append(path)
            except Exception:
                pass
    return deleted


def _trace_line(stage: str, message: str, previous: str = "") -> str:
    """
    ChuÃ¡ÂºÂ©n hÃƒÂ³a Tracelog thÃƒÂ nh chuÃ¡Â»â€”i nhiÃ¡Â»Âu dÃƒÂ²ng cÃƒÂ³ timestamp vÃƒÂ  stage rÃƒÂµ rÃƒÂ ng.

    DÃƒÂ¹ng Ã„â€˜Ã¡Â»Æ’ resume/pause dÃ¡Â»â€¦ hÃ†Â¡n: mÃ¡Â»â€”i row giÃ¡Â»Â¯ lÃ¡Â»â€¹ch sÃ¡Â»Â­ scrape + download thay vÃƒÂ¬
    bÃ¡Â»â€¹ ghi Ã„â€˜ÃƒÂ¨ mÃ¡ÂºÂ¥t trÃ¡ÂºÂ¡ng thÃƒÂ¡i trÃ†Â°Ã¡Â»â€ºc Ã„â€˜ÃƒÂ³.
    """
    stamp = datetime.now().strftime("%d-%m %H:%M")
    stage = lean_raw_value(stage).upper()
    message = " ".join(lean_raw_value(message).split())
    previous = "" if previous is None else str(previous).replace("\r\n", "\n").replace("\r", "\n")

    if len(message) > 220:
        message = message[:217].rstrip() + "..."

    entry = f"[{stamp}] {stage}\n  - {message}"
    history = [
        block.strip() for block in re.split(r"\n\s*\n", previous) if block and block.strip()
    ]

    def _trace_payload(block: str) -> str:
        compact = re.sub(r"^\[[^\]]+\]\s*", "", str(block or "").strip())
        return " ".join(compact.split())

    if history and _trace_payload(history[-1]) == _trace_payload(f"{stage}\n  - {message}"):
        history[-1] = entry
    else:
        history.append(entry)

    return "\n\n".join(history[-10:])


def _trace_line_with_file_path(
    stage: str,
    message: str,
    previous: str = "",
    file_path: object = "",
    path_label: str = "PATH",
) -> str:
    def _compact_trace_path(path: str, max_len: int = 92) -> str:
        normalized = os.path.abspath(path)
        if len(normalized) <= max_len:
            return normalized
        head = normalized[:44].rstrip("\\/")
        tail = normalized[-32:]
        tail = tail.lstrip("\\/")
        return f"{head}\\...\\{tail}"

    resolved_path = _extract_path_from_excel_value(file_path)
    if not resolved_path:
        fallback = _coerce_excel_text(file_path)
        if fallback and (re.match(r"^[A-Za-z]:[\/]", fallback) or fallback.startswith("\\")):
            resolved_path = os.path.abspath(os.path.expanduser(os.path.expandvars(fallback)))
    if resolved_path:
        message = f"{message} | {path_label}={_compact_trace_path(resolved_path)}"
    return _trace_line(stage, message, previous)


def _find_existing_download_artifact(
    row: dict,
    final_dir: str,
    year_tag: str,
    document_folder: str,
    manifest_data: Optional[dict] = None,
    expected_base: str = "",
) -> str:
    """Return the current physical artifact path if this row still has a saved file/folder."""
    root_abs = os.path.abspath(final_dir)
    year_root = os.path.join(root_abs, year_tag)
    meta = _parse_bot_metadata(row.get("Bot_Metadata", "{}"))
    manifest = manifest_data if isinstance(manifest_data, dict) else {}
    seen: set[str] = set()
    expected_business_key = _row_business_identity_key(row)
    expected_business_key_with_agency = _row_business_identity_key_with_agency(row)
    expected_so_den = _normalize(str(row.get("so_den", "")))
    expected_symbol = _normalize(str(row.get("so_ky_hieu_col", "")))

    def _normalize_download_name_token(text: str) -> str:
        token = _normalize(str(text or ""))
        token = re.sub(r"\d+$", "", token)
        return token

    expected_token = _normalize_download_name_token(expected_base)

    def _matches_expected_base(file_path: str) -> bool:
        if not expected_token:
            return False
        stem = os.path.splitext(os.path.basename(file_path))[0]
        stem = re.sub(r"[_\-\s]*\((\d+)\)$", "", stem.strip())
        stem_token = _normalize_download_name_token(stem)
        return bool(stem_token and stem_token == expected_token)

    def _candidate_manifest_payload(candidate_path: str) -> dict:
        manifest_path = _download_manifest_path(os.path.dirname(candidate_path))
        return _read_json_file(manifest_path) if manifest_path and os.path.exists(manifest_path) else {}

    def _manifest_matches_expected(payload: Optional[dict]) -> bool:
        if not expected_business_key:
            return True
        if not isinstance(payload, dict) or not payload:
            return False
        candidate_business_key = _row_business_identity_key_from_values(
            payload.get("so_den", ""),
            payload.get("so_ky_hieu", ""),
        )
        if not candidate_business_key or candidate_business_key != expected_business_key:
            return False
        candidate_business_key_with_agency = _row_business_identity_key_with_agency_from_values(
            payload.get("so_den", ""),
            payload.get("so_ky_hieu", ""),
            payload.get("agency", ""),
        )
        if (
            expected_business_key_with_agency
            and candidate_business_key_with_agency
            and candidate_business_key_with_agency != expected_business_key_with_agency
        ):
            return False
        return True

    def _path_matches_expected_row(candidate_path: str) -> bool:
        if not candidate_path or not os.path.exists(candidate_path):
            return False
        sibling_manifest = _candidate_manifest_payload(candidate_path)
        if sibling_manifest:
            return _manifest_matches_expected(sibling_manifest)
        if expected_so_den and expected_symbol:
            parent_name_norm = _normalize(os.path.basename(os.path.dirname(candidate_path)))
            if expected_so_den not in parent_name_norm or expected_symbol not in parent_name_norm:
                return False
        return True

    def _first_payload_in_folder(folder_path: str) -> str:
        if not folder_path or not os.path.isdir(folder_path):
            return ""
        preferred: list[str] = []
        fallback: list[str] = []
        try:
            for name in os.listdir(folder_path):
                if name == "_download_manifest.json":
                    continue
                candidate = os.path.join(folder_path, name)
                if not os.path.isfile(candidate):
                    continue
                full_candidate = os.path.abspath(candidate)
                if not _path_matches_expected_row(full_candidate):
                    continue
                if _matches_expected_base(full_candidate):
                    preferred.append(full_candidate)
                else:
                    fallback.append(full_candidate)
        except Exception:
            return ""
        if preferred:
            preferred.sort(key=lambda p: os.path.getmtime(p), reverse=True)
            return preferred[0]
        if fallback:
            fallback.sort(key=lambda p: os.path.getmtime(p), reverse=True)
            return fallback[0]
        return ""

    def _resolve_candidate(raw_value: object) -> str:
        candidate = _extract_path_from_excel_value(raw_value)
        if not candidate:
            fallback = _coerce_excel_text(raw_value)
            if fallback and (
                re.match(r"^[A-Za-z]:[\\/]", fallback) or fallback.startswith("\\\\")
            ):
                candidate = os.path.abspath(os.path.expanduser(os.path.expandvars(fallback)))
        if not candidate:
            return ""
        candidate = os.path.abspath(candidate)
        if candidate in seen:
            return ""
        seen.add(candidate)
        if os.path.isfile(candidate):
            return candidate if _path_matches_expected_row(candidate) else ""
        if os.path.isdir(candidate):
            return _first_payload_in_folder(candidate)
        return ""

    for raw_value in (
        row.get("download_path", row.get("ÄÆ°á»ng dáº«n file lÆ°u", "")),
        row.get("bundle_download_path", ""),
        meta.get("file_path", ""),
        meta.get("bundle_file_path", ""),
        manifest.get("file_path", ""),
        manifest.get("bundle_file_path", ""),
    ):
        resolved = _resolve_candidate(raw_value)
        if resolved:
            return resolved

    if document_folder:
        resolved = _resolve_candidate(document_folder)
        if resolved:
            return resolved

    if os.path.isdir(year_root):
        for key in ("saved_filename", "bundle_saved_filename"):
            saved_name = _coerce_excel_text(manifest.get(key, "")) or _coerce_excel_text(
                meta.get(key, "")
            )
            if not saved_name:
                continue
            if document_folder:
                resolved = _resolve_candidate(os.path.join(document_folder, saved_name))
                if resolved:
                    return resolved
            try:
                for match in glob.glob(os.path.join(year_root, "**", saved_name), recursive=True):
                    resolved = _resolve_candidate(match)
                    if resolved:
                        return resolved
            except Exception:
                continue
    if os.path.isdir(year_root):
        if expected_so_den and expected_symbol:
            try:
                wildcard = os.path.join(year_root, "**", "*")
                candidates = []
                for match in glob.glob(wildcard, recursive=True):
                    if not os.path.isfile(match):
                        continue
                    if not _path_matches_expected_row(match):
                        continue
                    name_norm = _normalize(os.path.basename(match))
                    if expected_so_den in name_norm and expected_symbol in name_norm:
                        candidates.append(os.path.abspath(match))
                if candidates:
                    candidates.sort(key=lambda p: os.path.getmtime(p), reverse=True)
                    return candidates[0]
            except Exception:
                pass
    return ""


def _existing_artifact_reject_reason(
    row: dict,
    final_dir: str,
    year_tag: str,
    candidate_path: str,
    manifest_data: Optional[dict] = None,
) -> tuple[str, dict]:
    if not candidate_path or not os.path.isfile(candidate_path):
        return "", {}

    payload = manifest_data if isinstance(manifest_data, dict) else {}
    if not payload:
        payload = _read_json_file(_download_manifest_path(os.path.dirname(candidate_path)))

    expected_business_key = _row_business_identity_key(row)
    expected_agency = _normalize(_row_resolved_download_agency_name(row))
    candidate_resolved_agency = _normalize(
        payload.get("resolved_agency", "") or payload.get("folder_agency", "")
    )
    current_meta = _parse_bot_metadata(row.get("Bot_Metadata", "{}"))
    current_popup_status = (
        payload.get("popup_guard_status", "") or current_meta.get("popup_guard_status", "")
    )
    current_popup_hits = (
        payload.get("popup_guard_hits", {}) or current_meta.get("popup_guard_hits", {})
    )
    current_popup_confidence = _popup_guard_confidence_score(
        current_popup_status,
        current_popup_hits,
    )

    digest = str(payload.get("file_sha256", "") or "").strip().lower()
    if not digest:
        try:
            digest = _sha256_file(candidate_path).strip().lower()
        except Exception:
            digest = ""

    year_root = os.path.join(os.path.abspath(final_dir), year_tag)
    peer_conflicts: list[dict] = []
    if digest and expected_business_key and os.path.isdir(year_root):
        for peer_manifest_path in glob.glob(
            os.path.join(year_root, "**", "_download_manifest.json"), recursive=True
        ):
            if os.path.normcase(os.path.abspath(peer_manifest_path)) == os.path.normcase(
                os.path.abspath(_download_manifest_path(os.path.dirname(candidate_path)))
            ):
                continue
            peer_payload = _read_json_file(peer_manifest_path)
            peer_digest = str(peer_payload.get("file_sha256", "") or "").strip().lower()
            if not peer_digest or peer_digest != digest:
                continue
            peer_business_key = _row_business_identity_key_from_values(
                peer_payload.get("so_den", ""),
                peer_payload.get("so_ky_hieu", ""),
            )
            if not peer_business_key or peer_business_key == expected_business_key:
                continue
            peer_popup_status = peer_payload.get("popup_guard_status", "")
            peer_popup_hits = peer_payload.get("popup_guard_hits", {})
            peer_popup_confidence = _popup_guard_confidence_score(
                peer_popup_status,
                peer_popup_hits,
            )
            peer_conflicts.append(
                {
                    "record_id": str(peer_payload.get("record_id", "") or ""),
                    "so_den": str(peer_payload.get("so_den", "") or ""),
                    "so_ky_hieu": str(peer_payload.get("so_ky_hieu", "") or ""),
                    "agency": str(peer_payload.get("agency", "") or ""),
                    "file_path": str(peer_payload.get("file_path", "") or ""),
                    "manifest_path": peer_manifest_path,
                    "popup_guard_status": peer_popup_status,
                    "popup_guard_hits": peer_popup_hits,
                    "popup_guard_confidence": peer_popup_confidence,
                }
            )
            if len(peer_conflicts) >= 5:
                break
    if peer_conflicts:
        peer_conflicts_sorted = sorted(
            peer_conflicts,
            key=lambda item: int(item.get("popup_guard_confidence", 0) or 0),
            reverse=True,
        )
        top_peer = peer_conflicts_sorted[0]
        top_peer_confidence = int(top_peer.get("popup_guard_confidence", 0) or 0)
        detail_payload = {
            "digest": digest,
            "current_popup_guard_status": current_popup_status,
            "current_popup_guard_hits": current_popup_hits,
            "current_popup_guard_confidence": current_popup_confidence,
            "peer_conflicts": peer_conflicts_sorted,
        }
        if top_peer_confidence > current_popup_confidence:
            detail_payload["decision"] = "reject_current_weaker_than_peer"
            return (
                "same_hash_cross_record_conflict_weaker_current",
                detail_payload,
            )
        if (
            top_peer_confidence == current_popup_confidence
            and current_popup_confidence <= 2
        ):
            detail_payload["decision"] = "reject_current_ambiguous_low_confidence"
            return (
                "same_hash_cross_record_conflict_ambiguous",
                detail_payload,
            )
        logger.info(
            "[HashConflictGuard] keep current record=%s over peers by popup_guard_confidence current=%s peer=%s",
            row.get("Record_ID", ""),
            current_popup_confidence,
            top_peer_confidence,
        )

    if expected_agency and candidate_resolved_agency and candidate_resolved_agency != expected_agency:
        return (
            "resolved_agency_mismatch",
            {
                "expected_agency": _row_resolved_download_agency_name(row),
                "candidate_resolved_agency": str(
                    payload.get("resolved_agency", "") or payload.get("folder_agency", "")
                ),
                "manifest_agency": str(payload.get("agency", "") or ""),
                "manifest_path": _download_manifest_path(os.path.dirname(candidate_path)),
            },
        )

    content_reason, content_detail = _download_content_identity_reject_reason(row, candidate_path)
    if content_reason:
        if isinstance(content_detail, dict):
            content_detail["manifest_path"] = _download_manifest_path(os.path.dirname(candidate_path))
        return content_reason, content_detail

    return "", {}


# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â
# SECTION 3 Ã¢â‚¬â€ TÃ¡ÂºÂ¦NG 2: DOM LAYER Ã‚Â· ZOMBIE KILLER
# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â


async def _kill_zombie_popups(scope) -> int:
    """
    TÃ¡ÂºÂ§ng 2 Ã‚Â· DOM/Render Ã¢â‚¬â€ Ã„â€˜ÃƒÂ³ng tÃ¡ÂºÂ¥t cÃ¡ÂºÂ£ dialog cÃƒÂ²n sÃƒÂ³t TRÃ†Â¯Ã¡Â»Å¡C mÃ¡Â»â€”i iteration.

    VÃ¡ÂºÂ¤N Ã„ÂÃ¡Â»â‚¬ (BUG-5): Khi download lÃ¡Â»â€”i giÃ¡Â»Â¯a chÃ¡Â»Â«ng, popup khÃƒÂ´ng Ã„â€˜Ã†Â°Ã¡Â»Â£c Ã„â€˜ÃƒÂ³ng.
    Iteration tiÃ¡ÂºÂ¿p theo dblclick vÃƒÂ o row Ã¢â€ â€™ click trÃƒÂºng popup cÃ…Â© Ã„â€˜ang overlay
    Ã¢â€ â€™ khÃƒÂ´ng mÃ¡Â»Å¸ popup mÃ¡Â»â€ºi Ã¢â€ â€™ silent fail (khÃƒÂ´ng error, khÃƒÂ´ng download).

    TÃ¡Â»â€˜i Ã†Â°u:
    - Ã†Â¯u tiÃƒÂªn Ã„â€˜ÃƒÂ³ng cÃƒÂ¡c dialog Ã„â€˜ang visible.
    - ChÃ¡Â»â€° fallback quÃƒÂ©t rÃ¡Â»â„¢ng nÃ¡ÂºÂ¿u khÃƒÂ´ng tÃƒÂ¬m thÃ¡ÂºÂ¥y container popup.
    - GiÃ¡ÂºÂ£m sleep Ã„â€˜Ã¡Â»Æ’ trÃƒÂ¡nh cÃ¡Â»â„¢ng dÃ¡Â»â€œn thÃ¡Â»Âi gian khi cÃƒÂ³ nhiÃ¡Â»Âu nÃƒÂºt Ã„â€˜ÃƒÂ³ng.

    NGUYÃƒÅ N TÃ¡ÂºÂ®C: Cleanup TRÃ†Â¯Ã¡Â»Å¡C iteration (defensive), khÃƒÂ´ng phÃ¡ÂºÂ£i sau lÃ¡Â»â€”i.
    """
    closed = 0
    container_sel = (
        ".ui-dialog:visible, .modal.show:visible, .modal.in:visible, #divDetail:visible"
    )
    close_sel = ".ui-dialog-titlebar-close, button.close[data-dismiss='modal'], button.close[data-dismiss='dialog'], [aria-label='Close'], [aria-label='Ã„ÂÃƒÂ³ng'], button:has-text('Ã„ÂÃƒÂ³ng'), button:has-text('Close')"
    try:
        containers = await scope.locator(container_sel).all()
        for dialog in containers:
            try:
                for btn in await dialog.locator(close_sel).all():
                    if await btn.is_visible(timeout=500):
                        await btn.evaluate("node => node.click()")
                        closed += 1
                        await asyncio.sleep(0.1)
            except Exception:
                pass

        if not closed:
            for btn in await scope.locator(close_sel).all():
                if await btn.is_visible(timeout=500):
                    await btn.evaluate("node => node.click()")
                    closed += 1
                    await asyncio.sleep(0.1)
    except Exception:
        pass  # Cleanup khÃƒÂ´ng Ã„â€˜Ã†Â°Ã¡Â»Â£c phÃƒÂ©p crash iteration
    if closed:
        logger.info(f"[ZombieKiller] Closed {closed} leftover popup(s).")
        await asyncio.sleep(0.2)
    return closed


# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â
# SECTION 4 Ã¢â‚¬â€ TÃ¡ÂºÂ¦NG 3: JS RUNTIME LAYER Ã‚Â· FUZZY ROW FINDER
# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â


def _search_scope_targets(scope):
    """TrÃ¡ÂºÂ£ vÃ¡Â»Â scope hiÃ¡Â»â€¡n tÃ¡ÂºÂ¡i vÃƒÂ  page cha nÃ¡ÂºÂ¿u cÃƒÂ³ Ã„â€˜Ã¡Â»Æ’ tÃƒÂ¬m search box rÃ¡Â»â„¢ng hÃ†Â¡n."""
    targets = [scope]
    parent_page = getattr(scope, "page", None)
    if parent_page is not None and parent_page is not scope:
        targets.append(parent_page)
    return targets


def _datatable_scope_targets(scope):
    """Return strict DataTable scopes. Do not use the parent page during downloads."""
    return [scope]


def _scope_debug_label(scope) -> str:
    try:
        kind = scope.__class__.__name__
    except Exception:
        kind = type(scope).__name__
    try:
        url = str(getattr(scope, "url", "") or "").strip()
    except Exception:
        url = ""
    if url:
        return f"{kind}<{url[:160]}>"
    return kind


def _scope_owner_page(scope):
    """Best-effort resolve the Playwright page that owns a scope/frame."""
    if scope is None:
        return None
    parent_page = getattr(scope, "page", None)
    if parent_page is not None:
        return parent_page
    if hasattr(scope, "context") and hasattr(scope, "goto"):
        return scope
    return None


_SEARCH_SELECTORS = (
    "#dt_basic_filter input[type='search']",
    "#dt_basic_filter input[type='search'][aria-controls='dt_basic']",
    "div.dataTables_filter input[type='search']",
    "div.dataTables_filter input[type='search'][aria-controls='dt_basic']",
    ".dataTables_filter input[type='search']",
    ".dataTables_filter input[type='search'][aria-controls='dt_basic']",
    "input[type='search'][aria-controls='dt_basic']",
)


async def _find_search_box(scope):
    """TÃƒÂ¬m ÃƒÂ´ search DataTable bÃ¡ÂºÂ±ng nhiÃ¡Â»Âu selector vÃƒÂ  cÃ¡ÂºÂ£ page cha nÃ¡ÂºÂ¿u cÃƒÂ³."""
    for candidate in _search_scope_targets(scope):
        try:
            box = candidate.get_by_role("searchbox").first
            if await box.count() > 0 and await box.is_visible(timeout=500):
                try:
                    strict_ok = await box.evaluate(
                        """
                        (node) => {
                            if (!node) return false;
                            const ariaControls = String(node.getAttribute('aria-controls') || '').toLowerCase();
                            if (ariaControls === 'dt_basic') return true;
                            return !!node.closest('#dt_basic_filter, .dataTables_filter');
                        }
                        """
                    )
                except Exception:
                    strict_ok = False
                if strict_ok:
                    return candidate, box, "role=searchbox"
        except Exception:
            pass

        for selector in _SEARCH_SELECTORS:
            try:
                box = candidate.locator(selector).first
                if await box.count() > 0 and await box.is_visible(timeout=500):
                    return candidate, box, selector
            except Exception:
                pass
        try:
            js_probe = await candidate.evaluate(
                """
                ([selectors]) => {
                    const normalize = (value) => String(value || '')
                        .normalize('NFD')
                        .replace(/[\\u0300-\\u036f]/g, '')
                        .toLowerCase();
                    const isVisible = (node) => {
                        if (!node) return false;
                        const rect = node.getBoundingClientRect();
                        const style = window.getComputedStyle(node);
                        return rect.width > 0
                            && rect.height > 0
                            && style.visibility !== 'hidden'
                            && style.display !== 'none';
                    };
                    const describe = (node) => {
                        if (!node) return '';
                        const parts = [];
                        if (node.id) parts.push('#' + node.id);
                        if (node.name) parts.push('name=' + node.name);
                        if (node.placeholder) parts.push('placeholder=' + node.placeholder);
                        if (node.getAttribute('aria-label')) parts.push('aria=' + node.getAttribute('aria-label'));
                        return parts.join(' | ');
                    };
                    const nodes = [];
                    for (const selector of selectors || []) {
                        try {
                            for (const node of document.querySelectorAll(selector)) {
                                nodes.push({ node, selector });
                            }
                        } catch (e) {}
                    }
                    const seen = new Set();
                    let best = null;
                    for (const item of nodes) {
                        const node = item.node;
                        if (!node || seen.has(node) || !isVisible(node)) continue;
                        seen.add(node);
                        const meta = normalize(
                            [
                                item.selector,
                                node.id,
                                node.name,
                                node.placeholder,
                                node.getAttribute('aria-label'),
                                node.closest('.dataTables_filter, #dt_basic_filter, #dt_basic_wrapper')
                                    ? 'datatable_filter'
                                    : '',
                            ].join(' ')
                        );
                        let score = 0;
                        const strictDatatable =
                            meta.includes('datatable_filter') ||
                            normalize(node.getAttribute('aria-controls') || '') === 'dt_basic';
                        if (!strictDatatable) continue;
                        if (meta.includes('datatable_filter')) score += 100;
                        if (meta.includes('search')) score += 30;
                        if (meta.includes('tim')) score += 25;
                        if (meta.includes('loc')) score += 20;
                        if (meta.includes('keyword')) score += 15;
                        if (meta.includes('dt_basic')) score += 10;
                        if (!best || score > best.score) {
                            best = {
                                score,
                                selector: item.selector,
                                descriptor: describe(node),
                            };
                        }
                    }
                    return best || null;
                }
                """,
                [list(_SEARCH_SELECTORS)],
            )
            if isinstance(js_probe, dict) and js_probe.get("selector"):
                box = candidate.locator(str(js_probe.get("selector"))).first
                if await box.count() > 0:
                    logger.info(
                        "[FuzzyFind-L3] JS located visible search box selector=%s scope=%s meta=%s",
                        js_probe.get("selector"),
                        _scope_debug_label(candidate),
                        js_probe.get("descriptor", ""),
                    )
                    return candidate, box, f"js:{js_probe.get('selector')}"
        except Exception as exc:
            logger.info(
                "[FuzzyFind-L3] JS probe for search box skipped scope=%s err=%s",
                _scope_debug_label(candidate),
                exc,
            )
    return None, None, None


async def _js_fill_visible_input(
    scope,
    selectors: list[str],
    value: str,
    *,
    prefer_datatable: bool = False,
    exclude_datatable: bool = False,
) -> dict:
    try:
        result = await scope.evaluate(
            """
            ([selectors, rawValue, preferDatatable, excludeDatatable]) => {
                const normalize = (value) => String(value || '')
                    .normalize('NFD')
                    .replace(/[\\u0300-\\u036f]/g, '')
                    .toLowerCase();
                const isVisible = (node) => {
                    if (!node) return false;
                    const rect = node.getBoundingClientRect();
                    const style = window.getComputedStyle(node);
                    return rect.width > 0
                        && rect.height > 0
                        && style.visibility !== 'hidden'
                        && style.display !== 'none';
                };
                const describe = (node, selector) => {
                    const parts = [];
                    if (selector) parts.push(selector);
                    if (node.id) parts.push('#' + node.id);
                    if (node.name) parts.push('name=' + node.name);
                    if (node.placeholder) parts.push('placeholder=' + node.placeholder);
                    const aria = node.getAttribute('aria-label');
                    if (aria) parts.push('aria=' + aria);
                    return parts.join(' | ');
                };
                const scored = [];
                const seen = new Set();
                for (const selector of selectors || []) {
                    let matched = [];
                    try {
                        matched = Array.from(document.querySelectorAll(selector));
                    } catch (e) {
                        matched = [];
                    }
                    for (const node of matched) {
                        if (!node || seen.has(node) || !isVisible(node)) continue;
                        seen.add(node);
                        if (node.disabled || node.readOnly) continue;
                        const inDatatable =
                            !!node.closest('#dt_basic_filter, .dataTables_filter, #dt_basic_wrapper .dataTables_filter, .dataTables_wrapper')
                            || normalize(node.getAttribute('aria-controls') || '') === 'dt_basic';
                        if (excludeDatatable && inDatatable) continue;
                        const meta = normalize([
                            selector,
                            node.id,
                            node.name,
                            node.placeholder,
                            node.getAttribute('aria-label'),
                            node.closest('label, .form-group, .input-group, .toolbar, .search, .filter')
                                ? (node.closest('label, .form-group, .input-group, .toolbar, .search, .filter').innerText || '')
                                : '',
                        ].join(' '));
                        let score = 0;
                        if (inDatatable) score += preferDatatable ? 100 : -100;
                        if (meta.includes('txtsearchdsvb')) score += 120;
                        if (meta.includes('keyword')) score += 40;
                        if (meta.includes('tu khoa')) score += 40;
                        if (meta.includes('nhap')) score += 30;
                        if (meta.includes('search')) score += 25;
                        if (meta.includes('tim')) score += 25;
                        if (meta.includes('loc')) score += 15;
                        if (node === document.activeElement) score += 5;
                        scored.push({ node, score, selector, inDatatable, meta });
                    }
                }
                scored.sort((a, b) => b.score - a.score);
                const picked = scored[0];
                if (!picked) {
                    return { ok: false, reason: 'no_visible_candidate' };
                }
                try {
                    picked.node.focus({ preventScroll: true });
                } catch (e) {}
                try {
                    picked.node.select && picked.node.select();
                } catch (e) {}
                picked.node.value = '';
                picked.node.dispatchEvent(new Event('input', { bubbles: true }));
                picked.node.dispatchEvent(new Event('change', { bubbles: true }));
                picked.node.value = String(rawValue || '');
                picked.node.dispatchEvent(new Event('input', { bubbles: true }));
                picked.node.dispatchEvent(new Event('change', { bubbles: true }));
                picked.node.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'Enter', code: 'Enter', keyCode: 13, which: 13 }));
                picked.node.dispatchEvent(new KeyboardEvent('keyup', { bubbles: true, key: 'Enter', code: 'Enter', keyCode: 13, which: 13 }));
                return {
                    ok: true,
                    selector: picked.selector,
                    descriptor: describe(picked.node, picked.selector),
                    value: String(picked.node.value || ''),
                    inDatatable: !!picked.inDatatable,
                    score: picked.score,
                    meta: picked.meta,
                };
            }
            """,
            [selectors, value, prefer_datatable, exclude_datatable],
        )
        if isinstance(result, dict):
            return result
    except Exception as exc:
        return {"ok": False, "reason": str(exc)}
    return {"ok": False, "reason": "unknown"}


async def _datatable_api_search(scope, table_sel: str, text: str) -> bool:
    """Fallback tÃƒÂ¬m kiÃ¡ÂºÂ¿m qua DataTable API nÃ¡ÂºÂ¿u DOM search box khÃƒÂ´ng thÃ¡ÂºÂ¥y."""
    js = """
        ([sel, value]) => {
            const table =
                document.querySelector(sel) ||
                document.querySelector('table.dataTable') ||
                document.querySelector('table.table') ||
                document.querySelector('table');
            if (!table) return false;
            const jq = window.jQuery || window.$;
            if (jq && jq.fn && jq.fn.dataTable) {
                try {
                    const dt = jq(table).DataTable();
                    if (!dt) return false;
                    dt.search(value).draw();
                    return true;
                } catch (e) {
                    // fall through to native input fallback below
                }
            }
            try {
                const input =
                    document.querySelector(sel + '_filter input[type="search"]') ||
                    document.querySelector(sel + '_filter input[type="text"]') ||
                    document.querySelector('div.dataTables_filter input[type="search"]') ||
                    document.querySelector('div.dataTables_filter input[type="text"]') ||
                    document.querySelector('.dataTables_filter input[type="search"]') ||
                    document.querySelector('.dataTables_filter input[type="text"]') ||
                    document.querySelector('input[type="search"]') ||
                    document.querySelector('input[type="text"]') ||
                    document.querySelector('input[placeholder*="Search"]') ||
                    document.querySelector('input[placeholder*="search"]') ||
                    document.querySelector('input[placeholder*="TÃƒÂ¬m"]') ||
                    document.querySelector('input[placeholder*="tÃƒÂ¬m"]') ||
                    document.querySelector('input[aria-label*="Search"]') ||
                    document.querySelector('input[aria-label*="search"]') ||
                    document.querySelector('input[aria-label*="TÃƒÂ¬m"]') ||
                    document.querySelector('input[aria-label*="tÃƒÂ¬m"]');
                if (!input) return false;
                input.focus();
                input.value = value;
                input.dispatchEvent(new Event('input', { bubbles: true }));
                input.dispatchEvent(new Event('change', { bubbles: true }));
                input.dispatchEvent(new KeyboardEvent('keyup', { bubbles: true, key: 'Enter' }));
                return true;
            } catch (e) {
                return false;
            }
        }
    """
    for candidate in _search_scope_targets(scope):
        try:
            ok = await candidate.evaluate(js, [table_sel, text])
            if ok:
                return True
        except Exception:
            pass
    return False


async def _datatable_api_clear(scope, table_sel: str) -> bool:
    """Fallback xÃƒÂ³a filter qua DataTable API."""
    js = """
        ([sel]) => {
            const table =
                document.querySelector(sel) ||
                document.querySelector('table.dataTable') ||
                document.querySelector('table.table') ||
                document.querySelector('table');
            if (!table) return false;
            const jq = window.jQuery || window.$;
            if (jq && jq.fn && jq.fn.dataTable) {
                try {
                    const dt = jq(table).DataTable();
                    if (!dt) return false;
                    dt.search("").draw();
                    return true;
                } catch (e) {
                    // fall through to native input fallback below
                }
            }
            try {
                const input =
                    document.querySelector(sel + '_filter input[type="search"]') ||
                    document.querySelector(sel + '_filter input[type="text"]') ||
                    document.querySelector('div.dataTables_filter input[type="search"]') ||
                    document.querySelector('div.dataTables_filter input[type="text"]') ||
                    document.querySelector('.dataTables_filter input[type="search"]') ||
                    document.querySelector('.dataTables_filter input[type="text"]') ||
                    document.querySelector('input[type="search"]') ||
                    document.querySelector('input[type="text"]') ||
                    document.querySelector('input[placeholder*="Search"]') ||
                    document.querySelector('input[placeholder*="search"]') ||
                    document.querySelector('input[placeholder*="TÃƒÂ¬m"]') ||
                    document.querySelector('input[placeholder*="tÃƒÂ¬m"]') ||
                    document.querySelector('input[aria-label*="Search"]') ||
                    document.querySelector('input[aria-label*="search"]') ||
                    document.querySelector('input[aria-label*="TÃƒÂ¬m"]') ||
                    document.querySelector('input[aria-label*="tÃƒÂ¬m"]');
                if (!input) return false;
                input.focus();
                input.value = "";
                input.dispatchEvent(new Event('input', { bubbles: true }));
                input.dispatchEvent(new Event('change', { bubbles: true }));
                input.dispatchEvent(new KeyboardEvent('keyup', { bubbles: true, key: 'Backspace' }));
                return true;
            } catch (e) {
                return false;
            }
        }
    """
    for candidate in _search_scope_targets(scope):
        try:
            ok = await candidate.evaluate(js, [table_sel])
            if ok:
                return True
        except Exception:
            pass
    return False


async def _search_trigger(
    scope,
    text: str,
    table_sel: str = "#dt_basic",
    collector: Optional[CollectionBehaviorBot] = None,
) -> bool:
    """
    TÃ¡ÂºÂ§ng 3 Ã‚Â· JS Runtime Ã¢â‚¬â€ Ã„â€˜iÃ¡Â»Ân ÃƒÂ´ search DataTable hoÃ¡ÂºÂ·c fallback qua DataTable API.
    """
    _dom_candidate, box, matched = await _find_search_box(scope)
    if box is not None:
        try:
            await box.click(timeout=2000)
            await box.fill("", timeout=2000)
            await asyncio.sleep(0.1)
            await box.fill(text, timeout=3000)
            await box.dispatch_event("input", {"bubbles": True})
            await box.dispatch_event("change", {"bubbles": True})
            await box.dispatch_event("keyup", {"key": "Enter", "keyCode": 13, "bubbles": True})
            await asyncio.sleep(0.2)
            logger.info(f"[FuzzyFind-L3] Using DOM search box ({matched})")
            if collector is not None:
                collector.record_search_path(
                    matched or "dom_search",
                    outcome="success",
                    detail=f"query={text[:120]}",
                )
            return True
        except Exception as exc:
            logger.warning(f"[FuzzyFind-L3] DOM search box error ({matched}): {exc}")
            if collector is not None:
                collector.record_search_path(
                    matched or "dom_search",
                    outcome="failure",
                    detail=f"query={text[:120]}; error={exc}",
                )
    for candidate in _search_scope_targets(scope):
        js_fill = await _js_fill_visible_input(
            candidate,
            list(_SEARCH_SELECTORS),
            text,
            prefer_datatable=True,
        )
        if js_fill.get("ok") and _coerce_excel_text(js_fill.get("value", "")) == _coerce_excel_text(text):
            logger.info(
                "[FuzzyFind-L3] Using JS-visible search fill selector=%s scope=%s meta=%s",
                js_fill.get("selector", ""),
                _scope_debug_label(candidate),
                js_fill.get("descriptor", ""),
            )
            if collector is not None:
                collector.record_search_path(
                    f"js_search:{js_fill.get('selector', 'candidate')}",
                    outcome="success",
                    detail=f"query={text[:120]}",
                )
            await asyncio.sleep(0.2)
            return True
        if js_fill.get("reason"):
            logger.info(
                "[FuzzyFind-L3] JS-visible search fill miss scope=%s reason=%s",
                _scope_debug_label(candidate),
                js_fill.get("reason"),
            )

    logger.warning("[FuzzyFind-L3] DOM search box not found, trying DataTable API...")
    if collector is not None:
        collector.record_search_path(
            "dom_search",
            outcome="failure",
            detail=f"query={text[:120]}; box_missing",
        )
    if await _datatable_api_search(scope, table_sel, text):
        logger.info("[FuzzyFind-L3] Using DataTable API to filter")
        if collector is not None:
            collector.record_search_path(
                "datatable_api",
                outcome="success",
                detail=f"query={text[:120]}",
            )
        await asyncio.sleep(0.2)
        return True
    if collector is not None:
        collector.record_search_path(
            "datatable_api",
            outcome="failure",
            detail=f"query={text[:120]}",
        )
    return False


async def _clear_search(scope, table_sel: str = "#dt_basic") -> None:
    """
    TÃ¡ÂºÂ§ng 3 Ã‚Â· JS Runtime Ã¢â‚¬â€ xÃƒÂ³a ÃƒÂ´ search, restore DataTable vÃ¡Â»Â Ã„â€˜Ã¡ÂºÂ§y Ã„â€˜Ã¡Â»Â§.
    """
    _candidate, box, matched = await _find_search_box(scope)
    if box is not None:
        try:
            await box.click(timeout=2000)
            await box.fill("", timeout=2000)
            await box.dispatch_event("input", {"bubbles": True})
            await box.dispatch_event("change", {"bubbles": True})
            await box.dispatch_event("keyup", {"key": "Backspace", "keyCode": 8, "bubbles": True})
            await asyncio.sleep(0.5)
        except Exception as exc:
            logger.warning(f"[FuzzyFind-L3] Could not clear DOM search box ({matched}): {exc}")
    else:
        for candidate in _search_scope_targets(scope):
            js_clear = await _js_fill_visible_input(
                candidate,
                list(_SEARCH_SELECTORS),
                "",
                prefer_datatable=True,
            )
            if js_clear.get("ok"):
                logger.info(
                    "[FuzzyFind-L3] Cleared search via JS selector=%s scope=%s",
                    js_clear.get("selector", ""),
                    _scope_debug_label(candidate),
                )
                break

    if await _datatable_api_clear(scope, table_sel):
        await asyncio.sleep(0.2)
        return


async def _portal_toolbar_search(
    scope,
    query: str,
    field_label: str = "",
    require_field_match: bool = False,
) -> bool:
    """Use the portal keyword toolbar shown above the grid, then let row guards verify."""
    query = _coerce_excel_text(query)
    if not query:
        return False

    def _norm_field(value: str) -> str:
        normalized = (
            unicodedata.normalize("NFD", str(value or ""))
            .encode("ascii", "ignore")
            .decode("ascii")
            .lower()
        )
        normalized = re.sub(r"[^a-z0-9]+", " ", normalized)
        return re.sub(r"\s+", " ", normalized).strip()

    def _canonical_field(value: str) -> str:
        token = _norm_field(value)
        compact = token.replace(" ", "")
        if ("ky" in token and "hieu" in token) or "kyhieu" in compact:
            return "so ky hieu"
        if ("so" in token and "den" in token) or token == "den" or "soden" in compact:
            return "so den"
        if ("co" in token and "quan" in token and "ban" in token and "hanh" in token) or (
            "coquanbanhanh" in compact
        ):
            return "co quan ban hanh"
        if ("ngay" in token and "den" in token) or "ngayden" in compact:
            return "ngay den"
        if ("trich" in token and "yeu" in token) or "trichyeu" in compact:
            return "trich yeu"
        return ""

    search_targets = _search_scope_targets(scope)
    canonical_field = _canonical_field(field_label) if field_label else ""
    if field_label and not canonical_field:
        logger.warning(
            "[PortalSearch] unsupported field_label=%s normalized=%s",
            field_label,
            _norm_field(field_label),
        )
        return False

    if canonical_field:
        selected = False
        field_probe_result = None
        for candidate_scope in search_targets:
            try:
                result = await candidate_scope.evaluate(
                    """
                    ([expected]) => {
                        const norm = (s) => String(s || '')
                            .normalize('NFD')
                            .replace(/[\\u0300-\\u036f]/g, '')
                            .toLowerCase()
                            .trim();
                        const isVisible = (node) => {
                            if (!node) return false;
                            const rect = node.getBoundingClientRect();
                            const style = window.getComputedStyle(node);
                            return rect.width > 0
                                && rect.height > 0
                                && style.visibility !== 'hidden'
                                && style.display !== 'none';
                        };
                        const isDatatableNode = (node) => {
                            if (!node) return false;
                            const ariaControls = norm(node.getAttribute && node.getAttribute('aria-controls'));
                            if (ariaControls === 'dt_basic') return true;
                            return !!node.closest('#dt_basic_wrapper, #dt_basic_filter, .dataTables_wrapper, .dataTables_filter');
                        };
                        const matchesField = (text, expectedNorm) => {
                            const t = norm(text);
                            if (!t) return false;
                            if (t === expectedNorm || t.includes(expectedNorm)) return true;
                            if (expectedNorm === 'so den') return t.includes('so') && t.includes('den');
                            if (expectedNorm === 'so ky hieu') return t.includes('ky') && t.includes('hieu');
                            if (expectedNorm === 'co quan ban hanh') return t.includes('co') && t.includes('quan') && t.includes('ban') && t.includes('hanh');
                            if (expectedNorm === 'ngay den') return t.includes('ngay') && t.includes('den');
                            if (expectedNorm === 'trich yeu') return t.includes('trich') && t.includes('yeu');
                            return false;
                        };
                        const expectedNorm = norm(expected);
                        const portalFieldConfig = {
                            'so den': { code: 'SO_DEN', liId: 'li_txt_so_den' },
                            'so ky hieu': { code: 'SO_KY_HIEU', liId: 'li_txt_so_kyhieu' },
                            'co quan ban hanh': { code: 'CO_QUAN_BAN_HANH', liId: 'li_txt_don_vi_banhanh' },
                            'ngay den': { code: 'NGAY_DEN', liId: 'li_txt_ngay_den' },
                            'trich yeu': { code: 'TRICH_YEU', liId: 'li_txt_trich_yeu' },
                        };
                        const portalField = portalFieldConfig[expectedNorm] || null;
                        const portalButton = document.querySelector('#btnVB_dsvb');
                        const portalMenu = document.querySelector('#menusearchVanBan_dsvb');
                        const portalToolbarReady =
                            !!portalButton &&
                            !!portalMenu &&
                            !isDatatableNode(portalButton) &&
                            isVisible(portalButton);
                        if (portalField && portalToolbarReady) {
                            const activePortal = norm(portalButton.innerText || portalButton.textContent || portalButton.value || '');
                            if (matchesField(activePortal, expectedNorm)) {
                                return { ok: true, method: 'portal-active-button', active: activePortal };
                            }
                            const portalOption = portalMenu.querySelector('#' + portalField.liId + ' a')
                                || portalMenu.querySelector('#' + portalField.liId)
                                || Array.from(portalMenu.querySelectorAll('a, li')).find((node) => {
                                    const text = norm(node.innerText || node.textContent || node.value || '');
                                    return matchesField(text, expectedNorm);
                                });
                            if (portalOption) {
                                try {
                                    portalButton.click();
                                } catch (e) {}
                                try {
                                    portalOption.click();
                                } catch (e) {
                                    try {
                                        if (typeof window.setFilter_dsvb === 'function' && portalField.code) {
                                            window.setFilter_dsvb(portalField.code);
                                        }
                                    } catch (fallbackErr) {}
                                }
                                const active = norm(portalButton.innerText || portalButton.textContent || portalButton.value || '');
                                const selectedText = norm(portalOption.innerText || portalOption.textContent || portalOption.value || '');
                                const optionLi = portalOption.closest('li');
                                const ok = matchesField(active, expectedNorm)
                                    || matchesField(selectedText, expectedNorm)
                                    || !!(optionLi && optionLi.classList.contains('active'));
                                if (ok) {
                                    return { ok: true, method: 'portal-menu', active, selectedText };
                                }
                                return {
                                    ok: false,
                                    reason: 'portal_option_not_activated',
                                    active,
                                    selectedText,
                                    expected: expectedNorm,
                                };
                            }
                            return { ok: false, reason: 'portal_option_missing', expected: expectedNorm };
                        }
                        if (portalField && (portalButton || portalMenu)) {
                            return {
                                ok: false,
                                reason: 'portal_toolbar_not_ready',
                                hasButton: !!portalButton,
                                hasMenu: !!portalMenu,
                                buttonVisible: !!(portalButton && isVisible(portalButton)),
                            };
                        }
                        const keywordInputSelectors = [
                            '#txtSearchDsvb',
                            'input#txtSearchDsvb',
                            'input[name="txtSearchDsvb"]',
                            'input[placeholder*="Nhập"]',
                            'input[placeholder*="nhập"]',
                            'input[placeholder*="keyword"]',
                            'input[placeholder*="Keyword"]'
                        ];
                        const keywordInput = keywordInputSelectors
                            .flatMap((selector) => {
                                try { return Array.from(document.querySelectorAll(selector)); } catch (e) { return []; }
                            })
                            .find((node) => isVisible(node) && !isDatatableNode(node));
                        const searchRoots = [];
                        if (keywordInput) {
                            let current = keywordInput;
                            for (let i = 0; i < 4 && current; i++) {
                                current = current.parentElement;
                                if (current && !searchRoots.includes(current) && !isDatatableNode(current)) {
                                    searchRoots.push(current);
                                }
                            }
                        }
                        searchRoots.push(document);
                        const queryWithinRoots = (selector) => {
                            const out = [];
                            for (const root of searchRoots) {
                                try {
                                    for (const node of Array.from(root.querySelectorAll(selector))) {
                                        if (!out.includes(node)) out.push(node);
                                    }
                                } catch (e) {}
                            }
                            return out;
                        };
                        const selects = queryWithinRoots('select').filter((node) => isVisible(node) && !isDatatableNode(node));
                        for (const select of selects) {
                            const active = norm(select.options[select.selectedIndex]?.textContent || select.value || '');
                            if (matchesField(active, expectedNorm)) {
                                return { ok: true, method: 'active-select', active };
                            }
                        }
                        for (const select of selects) {
                            const options = Array.from(select.options || []);
                            const option = options.find((opt) => matchesField(opt.textContent || opt.label || opt.value || '', expectedNorm));
                            if (option) {
                                select.value = option.value;
                                select.dispatchEvent(new Event('input', { bubbles: true }));
                                select.dispatchEvent(new Event('change', { bubbles: true }));
                                const active = norm(select.options[select.selectedIndex]?.textContent || select.value || '');
                                return { ok: matchesField(active, expectedNorm), method: 'select', active };
                            }
                        }
                        const triggers = queryWithinRoots(
                            'button.dropdown-toggle, .btn.dropdown-toggle, button, a.btn, a.dropdown-toggle, span.caret'
                        ).filter((node) => isVisible(node) && !isDatatableNode(node));
                        const activeDropdown = triggers.find((n) => {
                            const t = norm(n.innerText || n.textContent || n.value || '');
                            return matchesField(t, expectedNorm);
                        });
                        if (activeDropdown) {
                            const active = norm(activeDropdown.innerText || activeDropdown.textContent || activeDropdown.value || '');
                            return { ok: true, method: 'active-dropdown', active };
                        }
                        const dropdown = triggers.find((n) => {
                            const t = norm(n.innerText || n.textContent || n.value || '');
                            return t.includes('so ky hieu')
                                || t.includes('so den')
                                || t.includes('trich yeu')
                                || t.includes('ky hieu')
                                || t.includes('co quan ban hanh')
                                || t.includes('ngay den');
                        });
                        if (!dropdown) return { ok: false, reason: 'dropdown_missing' };
                        dropdown.click();
                        const dropdownRoot = dropdown.closest('.dropdown, .btn-group, .input-group') || dropdown.parentElement || document;
                        let options = Array.from(dropdownRoot.querySelectorAll('a, button, li, span')).filter(isVisible);
                        if (!options.length) {
                            options = Array.from(document.querySelectorAll('.dropdown-menu a, .dropdown-menu button, .dropdown-menu li, a, button, li, span')).filter(isVisible);
                        }
                        const option = options.find((n) => matchesField(n.innerText || n.textContent || n.value || '', expectedNorm));
                        if (!option) return { ok: false, reason: 'option_missing' };
                        option.click();
                        const active = norm(dropdown.innerText || dropdown.textContent || dropdown.value || '');
                        const selectedText = norm(option.innerText || option.textContent || option.value || '');
                        const ok = matchesField(active, expectedNorm) || matchesField(selectedText, expectedNorm);
                        return { ok, method: 'dropdown', active, selectedText };
                    }
                    """,
                    [canonical_field],
                )
                if isinstance(result, dict):
                    field_probe_result = result
                selected = bool(isinstance(result, dict) and result.get("ok"))
                if selected:
                    logger.info(
                        "[PortalSearch] selected field=%s via %s scope=%s",
                        canonical_field,
                        result.get("method", "unknown"),
                        _scope_debug_label(candidate_scope),
                    )
                    break
            except Exception as exc:
                logger.info(
                    "[PortalSearch] field-select probe failed field=%s scope=%s err=%s",
                    canonical_field,
                    _scope_debug_label(candidate_scope),
                    exc,
                )
        if not selected:
            if require_field_match:
                logger.warning(
                    "[PortalSearch] could not lock expected field='%s'; strict search aborted. detail=%s",
                    field_label,
                    field_probe_result,
                )
                return False
            logger.warning(
                "[PortalSearch] could not select expected field='%s'; fallback to current active field. detail=%s",
                field_label,
                field_probe_result,
            )
        await asyncio.sleep(0.1)

    portal_input_selectors = [
        "#txtSearchDsvb",
        "input#txtSearchDsvb",
        "input[name='txtSearchDsvb']",
    ]
    fallback_input_selectors = [
        "input[placeholder*='Nháº­p']",
        "input[placeholder*='nháº­p']",
        "input[placeholder*='keyword']",
        "input[placeholder*='Keyword']",
        "input[aria-label*='keyword']",
        "input[aria-label*='Keyword']",
        "input[type='text']",
        "input.form-control",
    ]
    portal_toolbar_present = False
    for candidate_scope in search_targets:
        try:
            portal_toolbar_present = bool(
                await candidate_scope.evaluate(
                    """
                    () => {
                        const isVisible = (node) => {
                            if (!node) return false;
                            const rect = node.getBoundingClientRect();
                            const style = window.getComputedStyle(node);
                            return rect.width > 0
                                && rect.height > 0
                                && style.visibility !== 'hidden'
                                && style.display !== 'none';
                        };
                        const input = document.querySelector('#txtSearchDsvb');
                        const button = document.querySelector('#btnVB_dsvb');
                        const menu = document.querySelector('#menusearchVanBan_dsvb');
                        return !!(
                            (input && isVisible(input))
                            || (button && menu && isVisible(button))
                        );
                    }
                    """
                )
            )
        except Exception:
            portal_toolbar_present = False
        if portal_toolbar_present:
            break
    input_selectors = list(portal_input_selectors)
    if not portal_toolbar_present:
        input_selectors.extend(fallback_input_selectors)
    box = None
    box_scope = scope
    typed_value = ""
    js_fill = {"ok": False}
    for candidate_scope in search_targets:
        for selector in input_selectors:
            try:
                loc = candidate_scope.locator(selector)
                count = await loc.count()
                for idx in range(count):
                    candidate = loc.nth(idx)
                    visible = False
                    try:
                        visible = await candidate.is_visible(timeout=350)
                    except Exception:
                        visible = False
                    if not visible:
                        continue
                    try:
                        is_toolbar_candidate = await candidate.evaluate(
                            """
                            (n) => {
                                if (!n) return false;
                                if (n.disabled || n.readOnly) return false;
                                const hiddenByStyle = n.offsetParent === null;
                                if (hiddenByStyle) return false;
                                if (n.closest('#dt_basic_wrapper, #dt_basic_filter, .dataTables_filter, #dt_basic_wrapper .dataTables_filter')) {
                                    return false;
                                }
                                const portalInput = document.querySelector('#txtSearchDsvb');
                                if (portalInput) {
                                    return n === portalInput
                                        || n.id === 'txtSearchDsvb'
                                        || String(n.name || '') === 'txtSearchDsvb';
                                }
                                return true;
                            }
                            """
                        )
                    except Exception:
                        is_toolbar_candidate = False
                    if is_toolbar_candidate:
                        box = candidate
                        box_scope = candidate_scope
                        break
                if box is not None:
                    break
            except Exception:
                continue
        if box is not None:
            break

    if box is not None:
        try:
            try:
                await box.click(timeout=1500)
            except Exception:
                pass
            try:
                await box.press("Control+A", timeout=900)
                await box.press("Backspace", timeout=900)
            except Exception:
                pass
            await box.fill("", timeout=1500)
            await box.type(query, delay=20, timeout=3500)
            await box.dispatch_event("input", {"bubbles": True})
            await box.dispatch_event("change", {"bubbles": True})
            try:
                typed_value = _coerce_excel_text(await box.input_value(timeout=1200))
            except Exception:
                typed_value = ""
        except Exception as exc:
            logger.warning("[PortalSearch] fill failed query=%s err=%s", query[:80], exc)

    if not typed_value:
        for candidate_scope in search_targets:
            js_fill = await _js_fill_visible_input(
                candidate_scope,
                input_selectors,
                query,
                exclude_datatable=True,
            )
            if js_fill.get("ok"):
                box_scope = candidate_scope
                typed_value = _coerce_excel_text(js_fill.get("value", ""))
                logger.info(
                    "[PortalSearch] JS filled toolbar input selector=%s scope=%s meta=%s",
                    js_fill.get("selector", ""),
                    _scope_debug_label(candidate_scope),
                    js_fill.get("descriptor", ""),
                )
                break
        if not typed_value:
            logger.warning(
                "[PortalSearch] keyword input not found/filled query=%s reason=%s",
                query[:80],
                js_fill.get("reason", "unknown"),
            )
            return False
    if portal_toolbar_present and js_fill.get("ok") and js_fill.get("selector") not in portal_input_selectors:
        logger.warning(
            "[PortalSearch] portal toolbar detected but JS fill touched non-portal selector=%s query=%s",
            js_fill.get("selector", ""),
            query[:80],
        )
        return False

    if _coerce_excel_text(typed_value) != query:
        logger.warning(
            "[PortalSearch] query not present in toolbar input after fill; expect=%s actual=%s",
            query[:80],
            typed_value[:80],
        )
        return False

    clicked = False
    try:
        clicked = await box_scope.evaluate(
            """
            () => {
                const norm = (s) => String(s || '')
                    .normalize('NFD').replace(/[\\u0300-\\u036f]/g, '')
                    .toLowerCase();
                const isVisible = (node) => {
                    if (!node) return false;
                    const rect = node.getBoundingClientRect();
                    const style = window.getComputedStyle(node);
                    return rect.width > 0
                        && rect.height > 0
                        && style.visibility !== 'hidden'
                        && style.display !== 'none';
                };
                const isDatatableNode = (node) => {
                    if (!node) return false;
                    const ariaControls = norm(node.getAttribute && node.getAttribute('aria-controls'));
                    if (ariaControls === 'dt_basic') return true;
                    return !!node.closest('#dt_basic_wrapper, #dt_basic_filter, .dataTables_wrapper, .dataTables_filter');
                };
                const portalInput = document.querySelector('#txtSearchDsvb');
                const portalRoots = [];
                if (portalInput) {
                    let current = portalInput;
                    for (let i = 0; i < 4 && current; i++) {
                        current = current.parentElement;
                        if (current && !portalRoots.includes(current) && !isDatatableNode(current)) {
                            portalRoots.push(current);
                        }
                    }
                }
                const nodes = [];
                const pushNodes = (root) => {
                    if (!root || !root.querySelectorAll) return;
                    for (const node of Array.from(root.querySelectorAll('button, a, input[type=button], input[type=submit]'))) {
                        if (isVisible(node) && !isDatatableNode(node) && !nodes.includes(node)) {
                            nodes.push(node);
                        }
                    }
                };
                for (const root of portalRoots) pushNodes(root);
                if (!nodes.length) pushNodes(document);
                for (const n of nodes) {
                    const text = norm(n.innerText || n.textContent || n.value || '');
                    if (text.includes('tim kiem') && !text.includes('nang cao')) {
                        n.click();
                        return true;
                    }
                }
                return false;
            }
            """
        )
    except Exception:
        clicked = False
    if not clicked and box is not None:
        try:
            await box.press("Enter", timeout=1500)
            clicked = True
        except Exception:
            clicked = False
    if not clicked:
        logger.info(
            "[PortalSearch] no explicit search button, relying on input events field=%s query=%s",
            field_label or "default",
            query[:80],
        )
        clicked = True

    await _datatable_processing_idle(scope, table_sel="#dt_basic", timeout=10000)
    logger.info(
        "[PortalSearch] query='%s' field='%s' input_scope=%s",
        query[:120],
        field_label or "default",
        _scope_debug_label(box_scope),
    )
    return True


async def _portal_find_row_via_exact_so_den(
    scope,
    row: dict,
    table_sel: str = "#dt_basic",
    collector: Optional[CollectionBehaviorBot] = None,
) -> tuple[Optional[object], bool, bool]:
    so_den = _coerce_excel_text((row or {}).get("so_den", "")).strip()
    if not so_den:
        return None, False, False
    norm_so_den = _normalize(so_den)
    norm_symbol = _normalize(str((row or {}).get("so_ky_hieu_col", "") or ""))
    norm_agency = _normalize(str((row or {}).get("don_vi_ban_hanh_col", "") or ""))
    search_touched = False
    for attempt in range(2):
        if attempt > 0:
            logger.info(
                "[PortalSearch][SoDenExact] retry same query attempt=%s so_den=%s symbol=%s",
                attempt + 1,
                so_den,
                row.get("so_ky_hieu_col", ""),
            )
            try:
                await _clear_search(scope, table_sel=table_sel)
                await _datatable_processing_idle(scope, table_sel=table_sel, timeout=8000)
            except Exception:
                await asyncio.sleep(0.6)

        if not await _portal_toolbar_search(
            scope,
            so_den,
            field_label="so den",
            require_field_match=True,
        ):
            search_touched = True
            if attempt < 1:
                await asyncio.sleep(0.6)
                continue
            logger.warning(
                "[PortalSearch][SoDenExact] strict field lock failed so_den=%s symbol=%s",
                so_den,
                row.get("so_ky_hieu_col", ""),
            )
            if collector is not None:
                collector.record_row_lookup(
                    "toolbar.so_den_exact",
                    outcome="blocked",
                    detail=f"so_den={so_den}; strict_field_lock_failed",
                    extra={"symbol": row.get("so_ky_hieu_col", "")},
                )
            return None, True, True

        search_touched = True
        try:
            await _datatable_processing_idle(scope, table_sel=table_sel, timeout=8000)
        except Exception:
            await asyncio.sleep(0.5)

        try:
            idx = await scope.evaluate(
                """
                ([sel, normSoDen, normSymbol, normAgency]) => {
                    const normalize = (value) => String(value || '')
                        .normalize('NFD')
                        .replace(/[\\u0300-\\u036f]/g, '')
                        .toLowerCase()
                        .replace(/[\\u2013\\u2014\\u2212\\u2010\\u2011]/g, '-')
                        .replace(/[\\s\\u00a0\\u200b\\u200c\\u200d\\ufeff]+/g, '')
                        .replace(/[^a-z0-9]+/g, '');
                    const rows = Array.from(document.querySelectorAll(sel + " tbody tr:not(.dataTables_empty)"));
                    if (!rows.length || !normSoDen) return -1;
                    let bestIdx = -1;
                    let bestScore = -1;
                    for (let i = 0; i < rows.length; i++) {
                        const rowNode = rows[i];
                        const cells = Array.from(rowNode.querySelectorAll('td')).map((td) => normalize(td.innerText || td.textContent || ''));
                        const blob = normalize(rowNode.innerText || rowNode.textContent || '');
                        if (!blob.includes(normSoDen) && !cells.some((cell) => cell.includes(normSoDen))) continue;
                        let score = 0;
                        if (cells.some((cell) => cell === normSoDen)) score += 100;
                        else if (cells.some((cell) => cell.startsWith(normSoDen) || cell.endsWith(normSoDen))) score += 75;
                        else if (cells.some((cell) => cell.includes(normSoDen))) score += 55;
                        else if (blob.includes(normSoDen)) score += 20;
                        if (normSymbol && blob.includes(normSymbol)) score += 8;
                        if (normAgency && blob.includes(normAgency)) score += 5;
                        if (score > bestScore) {
                            bestScore = score;
                            bestIdx = i;
                        }
                    }
                    return bestScore >= 55 ? bestIdx : -1;
                }
                """,
                [table_sel, norm_so_den, norm_symbol, norm_agency],
            )
            if isinstance(idx, int) and idx >= 0:
                rows = scope.locator(f"{table_sel} tbody tr:not(.dataTables_empty)")
                if await rows.count() > idx:
                    logger.info(
                        "[PortalSearch][SoDenExact] matched row idx=%s so_den=%s symbol=%s",
                        idx,
                        so_den,
                        row.get("so_ky_hieu_col", ""),
                    )
                    if collector is not None:
                        collector.record_row_lookup(
                            "toolbar.so_den_exact",
                            outcome="success",
                            detail=f"so_den={so_den}; idx={idx}",
                            extra={"symbol": row.get("so_ky_hieu_col", "")},
                        )
                    _mark_portal_match_hint(
                        row,
                        "toolbar.so_den_exact",
                        exact=True,
                    )
                    return rows.nth(idx), True, False
        except Exception as exc:
            logger.warning("[PortalSearch][SoDenExact] resolve failed: %s", exc)

    if collector is not None:
        collector.record_row_lookup(
            "toolbar.so_den_exact",
            outcome="failure",
            detail=f"so_den={so_den}",
            extra={"symbol": row.get("so_ky_hieu_col", "")},
        )
    return None, search_touched, False


def _download_toolbar_lookup_steps(row: Optional[dict]) -> list[tuple[str, str]]:
    row = row or {}
    steps: list[tuple[str, str]] = []
    so_den = _coerce_excel_text(row.get("so_den", "")).strip()
    symbol = _coerce_excel_text(row.get("so_ky_hieu_col", "")).strip()
    if so_den:
        steps.append(("so den", so_den))
    if symbol:
        steps.append(("so ky hieu", symbol))
    return steps


def _download_toolbar_fields_for_row(row: Optional[dict]) -> list[str]:
    return [field for field, _query in _download_toolbar_lookup_steps(row)] or ["so den"]


async def _portal_pick_visible_row_by_scrape_hint(
    scope,
    row: dict,
    *,
    table_sel: str = "#dt_basic",
    log_prefix: str = "[PortalVisibleRow]",
) -> Optional[object]:
    target_page = _coerce_page_number(row.get("page_scraped"))
    current_page = await _datatable_current_page(scope, table_sel=table_sel)
    if target_page and current_page and target_page != current_page:
        logger.info(
            "%s skipped page_mismatch current=%s target=%s so_den=%s",
            log_prefix,
            current_page,
            target_page,
            row.get("so_den", ""),
        )
        return None

    rows = scope.locator(f"{table_sel} tbody tr:not(.dataTables_empty)")
    try:
        row_count = await rows.count()
    except Exception:
        row_count = 0
    if row_count <= 0:
        return None

    candidate_indexes: list[int] = []
    for raw_idx in [
        _coerce_nonneg_int(row.get("page_row_index")),
        _coerce_nonneg_int(row.get("raw_row_order")),
    ]:
        if raw_idx is None:
            continue
        for candidate in [raw_idx, raw_idx % row_count]:
            if candidate is None or candidate < 0 or candidate >= row_count:
                continue
            if candidate not in candidate_indexes:
                candidate_indexes.append(candidate)
    if not candidate_indexes:
        return None

    norm_so_den = _normalize(str(row.get("so_den", "") or ""))
    norm_symbol = _normalize(str(row.get("so_ky_hieu_col", "") or ""))
    norm_agency = _normalize(str(row.get("don_vi_ban_hanh_col", "") or ""))
    for idx in candidate_indexes:
        row_loc = rows.nth(idx)
        row_text = ""
        try:
            row_text = await row_loc.inner_text(timeout=1200)
        except Exception:
            row_text = ""
        blob = _normalize(row_text)
        if not blob:
            continue
        if norm_so_den and norm_so_den not in blob:
            continue
        if norm_symbol and norm_symbol not in blob:
            continue
        if norm_agency and norm_agency not in blob and norm_so_den and norm_symbol:
            logger.info(
                "%s partial hit idx=%s page=%s so_den=%s symbol=%s (agency missing on row text)",
                log_prefix,
                idx,
                current_page or target_page,
                row.get("so_den", ""),
                row.get("so_ky_hieu_col", ""),
            )
        else:
            logger.info(
                "%s hit idx=%s page=%s so_den=%s symbol=%s",
                log_prefix,
                idx,
                current_page or target_page,
                row.get("so_den", ""),
                row.get("so_ky_hieu_col", ""),
            )
        _mark_portal_match_hint(
            row,
            "visible_row.scrape_hint",
            exact=True,
            current_page=current_page or target_page,
        )
        return row_loc
    logger.info(
        "%s miss candidates=%s page=%s so_den=%s symbol=%s",
        log_prefix,
        candidate_indexes,
        current_page or target_page,
        row.get("so_den", ""),
        row.get("so_ky_hieu_col", ""),
    )
    return None


async def _portal_find_row_via_exact_toolbar_key(
    scope,
    row: dict,
    *,
    field_label: str,
    query: str,
    table_sel: str = "#dt_basic",
    collector: Optional[CollectionBehaviorBot] = None,
) -> tuple[Optional[object], bool, bool]:
    query = _coerce_excel_text(query).strip()
    if not query:
        return None, False, False
    canonical_field = _normalize(field_label)
    if canonical_field == _normalize("so den"):
        return await _portal_find_row_via_exact_so_den(
            scope, row, table_sel=table_sel, collector=collector
        )
    if canonical_field != _normalize("so ky hieu"):
        return None, False, False

    norm_so_den = _normalize(str((row or {}).get("so_den", "") or ""))
    norm_agency = _normalize(str((row or {}).get("don_vi_ban_hanh_col", "") or ""))
    search_touched = False
    query_variants = _toolbar_query_variants("so ky hieu", query)
    for variant_index, query_variant in enumerate(query_variants):
        norm_query = _normalize(query_variant)
        for attempt in range(2):
            if variant_index > 0 or attempt > 0:
                retry_label = "retry same query" if attempt > 0 else "query variant"
                logger.info(
                    "[PortalSearch][SymbolExact] %s attempt=%s symbol=%s variant=%s so_den=%s",
                    retry_label,
                    attempt + 1,
                    query,
                    query_variant,
                    row.get("so_den", ""),
                )
                try:
                    await _clear_search(scope, table_sel=table_sel)
                    await _datatable_processing_idle(scope, table_sel=table_sel, timeout=8000)
                except Exception:
                    await asyncio.sleep(0.6)

            if not await _portal_toolbar_search(
                scope,
                query_variant,
                field_label="so ky hieu",
                require_field_match=True,
            ):
                search_touched = True
                if attempt < 1:
                    await asyncio.sleep(0.6)
                    continue
                logger.warning(
                    "[PortalSearch][SymbolExact] strict field lock failed symbol=%s variant=%s so_den=%s",
                    query,
                    query_variant,
                    row.get("so_den", ""),
                )
                if collector is not None:
                    collector.record_row_lookup(
                        "toolbar.so_ky_hieu_exact",
                        outcome="blocked",
                        detail=f"symbol={query}; variant={query_variant}; strict_field_lock_failed",
                        extra={"so_den": row.get("so_den", "")},
                    )
                return None, True, True

            search_touched = True
            try:
                await _datatable_processing_idle(scope, table_sel=table_sel, timeout=8000)
            except Exception:
                await asyncio.sleep(0.5)

            try:
                idx = await scope.evaluate(
                """
                ([sel, normQuery, normSoDen, normAgency]) => {
                    const normalize = (value) => String(value || '')
                        .normalize('NFD')
                        .replace(/[\\u0300-\\u036f]/g, '')
                        .toLowerCase()
                        .replace(/[\\u2013\\u2014\\u2212\\u2010\\u2011]/g, '-')
                        .replace(/[\\s\\u00a0\\u200b\\u200c\\u200d\\ufeff]+/g, '')
                        .replace(/[^a-z0-9]+/g, '');
                    const rows = Array.from(document.querySelectorAll(sel + " tbody tr:not(.dataTables_empty)"));
                    if (!rows.length || !normQuery) return -1;
                    let bestIdx = -1;
                    let bestScore = -1;
                    for (let i = 0; i < rows.length; i++) {
                        const rowNode = rows[i];
                        const cells = Array.from(rowNode.querySelectorAll('td')).map((td) => normalize(td.innerText || td.textContent || ''));
                        const blob = normalize(rowNode.innerText || rowNode.textContent || '');
                        if (!blob.includes(normQuery) && !cells.some((cell) => cell.includes(normQuery))) continue;
                        let score = 0;
                        if (cells.some((cell) => cell === normQuery)) score += 100;
                        else if (cells.some((cell) => cell.startsWith(normQuery) || cell.endsWith(normQuery))) score += 75;
                        else if (cells.some((cell) => cell.includes(normQuery))) score += 55;
                        else if (blob.includes(normQuery)) score += 20;
                        if (normSoDen && blob.includes(normSoDen)) score += 8;
                        if (normAgency && blob.includes(normAgency)) score += 5;
                        if (score > bestScore) {
                            bestScore = score;
                            bestIdx = i;
                        }
                    }
                    return bestScore >= 55 ? bestIdx : -1;
                }
                """,
                    [table_sel, norm_query, norm_so_den, norm_agency],
                )
                if isinstance(idx, int) and idx >= 0:
                    rows = scope.locator(f"{table_sel} tbody tr:not(.dataTables_empty)")
                    if await rows.count() > idx:
                        logger.info(
                            "[PortalSearch][SymbolExact] matched row idx=%s symbol=%s variant=%s so_den=%s",
                            idx,
                            query,
                            query_variant,
                            row.get("so_den", ""),
                        )
                        if collector is not None:
                            collector.record_row_lookup(
                                "toolbar.so_ky_hieu_exact",
                                outcome="success",
                                detail=f"symbol={query}; variant={query_variant}; idx={idx}",
                                extra={"so_den": row.get("so_den", "")},
                            )
                        _mark_portal_match_hint(
                            row,
                            "toolbar.so_ky_hieu_exact",
                            exact=True,
                        )
                        return rows.nth(idx), True, False
            except Exception as exc:
                logger.warning("[PortalSearch][SymbolExact] resolve failed: %s", exc)

    if collector is not None:
        collector.record_row_lookup(
            "toolbar.so_ky_hieu_exact",
            outcome="failure",
            detail=f"symbol={query}; variants={query_variants}",
            extra={"so_den": row.get("so_den", "")},
        )
    return None, search_touched, False


async def _portal_toolbar_find_row(
    scope,
    row: dict,
    table_sel: str = "#dt_basic",
    collector: Optional[CollectionBehaviorBot] = None,
    toolbar_fields: Optional[list[str]] = None,
) -> tuple[Optional[object], bool, bool]:
    """Find a row through the portal toolbar before relying on brittle page jumps."""
    search_touched = False
    blocked_fields: list[str] = []
    allowed_fields = {
        _normalize(field)
        for field in (toolbar_fields or _download_toolbar_fields_for_row(row))
        if _coerce_excel_text(field)
    }
    if not allowed_fields:
        allowed_fields = {_normalize("so den")}

    attempts = [
        (field_label, query)
        for field_label, query in _download_toolbar_lookup_steps(row)
        if _normalize(field_label) in allowed_fields
    ]

    if attempts:
        logger.info(
            "[PortalSearch] strict download lookup active: master tab search uses %s; agency reserved for confirmation.",
            " -> ".join(field_label for field_label, _query in attempts),
        )

    for field_label, query in attempts:
        found, search_applied, search_blocked = await _portal_find_row_via_exact_toolbar_key(
            scope,
            row,
            field_label=field_label,
            query=query,
            table_sel=table_sel,
            collector=collector,
        )
        if search_applied:
            search_touched = True
        if search_blocked:
            blocked_fields.append(field_label)
            logger.warning(
                "[PortalSearch] strict field lock blocked field=%s query=%s; trying next guarded lookup path.",
                field_label,
                query[:120],
            )
            try:
                await _clear_search(scope, table_sel=table_sel)
                await _datatable_processing_idle(scope, table_sel=table_sel, timeout=8000)
            except Exception as exc:
                logger.warning(
                    "[PortalSearch] cleanup after blocked field failed field=%s: %s",
                    field_label,
                    exc,
                )
            continue
        if found is not None:
            logger.info("[PortalSearch] Found row via field=%s query=%s", field_label, query[:120])
            return found, True, False
        if search_applied:
            try:
                await _clear_search(scope, table_sel=table_sel)
                await _datatable_processing_idle(scope, table_sel=table_sel, timeout=8000)
            except Exception as exc:
                logger.warning("[PortalSearch] cleanup after miss failed field=%s: %s", field_label, exc)
    if search_touched:
        logger.info(
            "[PortalSearch] strict master-tab lookup miss after attempts=%s; will not broaden to agency search.",
            ",".join(field_label for field_label, _query in attempts) or "none",
        )
    if blocked_fields:
        logger.warning(
            "[PortalSearch] blocked strict fields=%s; continue with guarded fuzzy fallback.",
            ",".join(blocked_fields),
        )
    return None, search_touched, False


async def _fuzzy_find_row(
    scope,
    symbol: str,
    trid: Optional[str] = None,
    flyid: Optional[str] = None,
    table_sel: str = "#dt_basic",
) -> tuple[Optional[object], bool]:
    """
    TÃ¡ÂºÂ§ng 2+3 Ã‚Â· DOM + JS Runtime Ã¢â‚¬â€ tÃƒÂ¬m <tr> vÃ¡Â»â€ºi 3 lÃ¡Â»â€ºp chiÃ¡ÂºÂ¿n lÃ†Â°Ã¡Â»Â£c tÃ„Æ’ng dÃ¡ÂºÂ§n.

    VÃ¡ÂºÂ¤N Ã„ÂÃ¡Â»â‚¬ (BUG-2): Code cÃ…Â© dÃƒÂ¹ng :has-text() Ã¢â€ â€™ fail khi whitespace/encoding khÃƒÂ¡c.
    NhÃƒÂ¡y Ã„â€˜Ã†Â¡n trong symbol gÃƒÂ¢y CSS selector parse error.

    Ã¢â€Å’Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€Â
    Ã¢â€â€š LÃ¡Â»Å¡P 1 Ã‚Â· Attribute selector tr[tridrecord='X']   O(1), nhanh nhÃ¡ÂºÂ¥t  Ã¢â€â€š
    Ã¢â€Å“Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€Â¤
    Ã¢â€â€š LÃ¡Â»Å¡P 2 Ã‚Â· JS evaluate() scan Ã¢â‚¬â€ 1 round-trip cho N rows              Ã¢â€â€š
    Ã¢â€â€š   Thay vÃƒÂ¬ N lÃ¡ÂºÂ§n locator.text_content() = NÃƒâ€”3ms round-trips        Ã¢â€â€š
    Ã¢â€Å“Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€Â¤
    Ã¢â€â€š LÃ¡Â»Å¡P 3 Ã‚Â· Search box filter Ã¢â€ â€™ retry LÃ¡Â»â€ºp 1+2                         Ã¢â€â€š
    Ã¢â€â€š   ChÃ¡ÂºÂ­m nhÃ¡ÂºÂ¥t (~3-5s), chÃ¡Â»â€° dÃƒÂ¹ng khi hai lÃ¡Â»â€ºp trÃƒÂªn thÃ¡ÂºÂ¥t bÃ¡ÂºÂ¡i           Ã¢â€â€š
    Ã¢â€â€š   SAU KHI DÃƒâ„¢NG: caller PHÃ¡ÂºÂ¢I gÃ¡Â»Âi _clear_search()                   Ã¢â€â€š
    Ã¢â€â€Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€Ëœ
    """
    norm = _normalize(symbol)

    # Ã¢â€â‚¬Ã¢â€â‚¬ LÃ¡Â»â€ºp 1: attribute selector Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
    selectors = []
    for attr, val in [("tridrecord", trid), ("flyid", flyid)]:
        if val and str(val).strip() not in ("", "None", "nan"):
            selectors.append(f"tr[{attr}='{str(val).replace(chr(39), chr(92)+chr(39))}']")

    if selectors:
        try:
            loc = scope.locator(", ".join(selectors))
            if await loc.count() > 0:
                logger.info("[FuzzyFind-L1] Found via attribute selector")
                return loc.first, False
        except Exception:
            pass

    # Ã¢â€â‚¬Ã¢â€â‚¬ LÃ¡Â»â€ºp 2: JS evaluate() scan (1 round-trip) Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
    try:
        idx: int = await scope.evaluate(
            """
            ([sel, norm]) => {
                const tbody = document.querySelector(sel + ' tbody');
                if (!tbody) return -1;
                const rows = tbody.querySelectorAll('tr');
                for (let i = 0; i < rows.length; i++) {
                    const t = (rows[i].innerText || rows[i].textContent || '')
                        .replace(/[\\s\\u00a0\\u200b\\u200c\\u200d\\ufeff]+/g, '')
                        .toLowerCase()
                        .replace(/[\\u2013\\u2014\\u2212\\u2010\\u2011]/g, '-');
                    if (t.includes(norm)) return i;
                }
                return -1;
            }
            """,
            [table_sel, norm],
        )
        if idx >= 0:
            logger.info(f"[FuzzyFind-L2] Found at index {idx}")
            return scope.locator(f"{table_sel} tbody tr").nth(idx), False
    except Exception as e:
        logger.warning(f"[FuzzyFind-L2] Error: {e}")

    # Ã¢â€â‚¬Ã¢â€â‚¬ LÃ¡Â»â€ºp 3: search trigger Ã¢â€ â€™ filter Ã¢â€ â€™ retry Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
    logger.warning(f"[FuzzyFind-L3] '{symbol}' not found - trying search box...")
    search_applied = await _search_trigger(scope, symbol, table_sel=table_sel)
    if not search_applied:
        logger.error("[FuzzyFind-L3] Search box or DataTable API not found. Giving up.")
        return None, False

    # ChÃ¡Â»Â DataTable redraw Ã¢â‚¬â€ signal-based, khÃƒÂ´ng sleep cÃ¡Â»Â©ng
    try:
        await scope.wait_for_function(
            f"""
            () => {{
                const p = document.querySelector('{table_sel}_processing');
                if (p && p.style.display !== 'none') return false;
                const tb = document.querySelector('{table_sel} tbody');
                if (!tb) return false;
                return tb.querySelectorAll('tr:not(.dataTables_empty)').length > 0;
            }}
            """,
            timeout=8000,
        )
    except Exception:
        await asyncio.sleep(3)

    # Retry LÃ¡Â»â€ºp 1 sau search
    if selectors:
        try:
            loc = scope.locator(", ".join(selectors))
            if await loc.count() > 0:
                logger.info("[FuzzyFind-L3->L1] Found via attribute selector")
                return loc.first, search_applied
        except Exception:
            pass

    # Retry LÃ¡Â»â€ºp 2 sau search
    try:
        idx = await scope.evaluate(
            """
            ([sel, norm]) => {
                const tbody = document.querySelector(sel + ' tbody');
                if (!tbody) return -1;
                const rows = tbody.querySelectorAll('tr:not(.dataTables_empty)');
                for (let i = 0; i < rows.length; i++) {
                    const t = (rows[i].innerText || rows[i].textContent || '')
                        .replace(/[\\s\\u00a0\\u200b\\u200c\\u200d\\ufeff]+/g, '')
                        .toLowerCase()
                        .replace(/[\\u2013\\u2014\\u2212\\u2010\\u2011]/g, '-');
                    if (t.includes(norm)) return i;
                }
                return -1;
            }
            """,
            [table_sel, norm],
        )
        if idx >= 0:
            logger.info(f"[FuzzyFind-L3->L2] Found after search at index {idx}")
            return (
                scope.locator(f"{table_sel} tbody tr:not(.dataTables_empty)").nth(idx),
                search_applied,
            )
    except Exception as e:
        logger.error(f"[FuzzyFind-L3->L2] Error: {e}")

    if search_applied:
        await _clear_search(scope, table_sel=table_sel)
    logger.error(f"[FuzzyFind] All 3 layers failed. symbol='{symbol}' norm='{norm}'")
    return None, search_applied


async def _fuzzy_find_row_robust(
    scope,
    symbol: str,
    so_den: Optional[str] = None,
    trich_yeu: Optional[str] = None,
    agency: Optional[str] = None,
    ngay_den: Optional[str] = None,
    trid: Optional[str] = None,
    flyid: Optional[str] = None,
    raw_row_order: Optional[int] = None,
    page_row_index: Optional[int] = None,
    table_sel: str = "#dt_basic",
    collector: Optional[CollectionBehaviorBot] = None,
    allow_search_trigger: bool = True,
) -> tuple[Optional[object], bool]:
    """
    Resolver Ã¡Â»â€¢n Ã„â€˜Ã¡Â»â€¹nh hÃ†Â¡n cho portal cÃ…Â©.

    ChiÃ¡ÂºÂ¿n lÃ†Â°Ã¡Â»Â£c:
      1) Attribute selector (`tridrecord`, `flyid`)
      2) DÃƒÂ²ng Ã„â€˜ÃƒÂ£ lÃ†Â°u lÃƒÂºc scrape (`raw_row_order`, `page_row_index`)
      3) JS scan theo row/cell text
      4) Search box / DataTable API, giÃ¡Â»Â›i háº¡n vÃ o business keys chÃ­nh
    """

    norm_symbol = _normalize(symbol)
    search_queries = []
    primary_queries = [
        _coerce_excel_text(so_den),
        _coerce_excel_text(symbol),
        _coerce_excel_text(agency),
    ]
    for query in primary_queries:
        if query and query not in search_queries:
            search_queries.append(query)
    if not search_queries:
        fallback_query = _coerce_excel_text(trich_yeu)
        if fallback_query:
            search_queries.append(fallback_query)

    logger.info(
        "[FuzzyFind] start "
        f"symbol='{symbol}' so_den='{so_den or ''}' "
        f"raw_row_order={raw_row_order} page_row_index={page_row_index}"
    )

    def _match_text(text: str) -> bool:
        norm_text = _normalize(text)
        if not norm_text:
            return False
        norm_so_den = _normalize(str(so_den or ""))
        norm_agency = _normalize(str(agency or ""))
        has_symbol = bool(norm_symbol)
        has_so_den = bool(norm_so_den)
        if has_symbol and has_so_den:
            if not (norm_so_den in norm_text and norm_symbol in norm_text):
                return False
            if norm_agency and norm_agency not in norm_text:
                return False
            return True
        if has_so_den and norm_agency:
            return norm_so_den in norm_text and norm_agency in norm_text
        if has_symbol and norm_agency:
            return norm_symbol in norm_text and norm_agency in norm_text
        if has_symbol:
            return norm_symbol in norm_text
        if has_so_den:
            return norm_so_den in norm_text
        for token in (
            _normalize(str(trich_yeu or "")),
            _normalize(str(agency or "")),
            _normalize(str(trid or "")),
            _normalize(str(flyid or "")),
        ):
            if token and token in norm_text:
                return True
        return False

    selectors = []
    for attr, val in [("tridrecord", trid), ("flyid", flyid)]:
        if val and str(val).strip() not in ("", "None", "nan"):
            safe_val = str(val).replace(chr(39), chr(92) + chr(39))
            selectors.append(f"tr[{attr}='{safe_val}']")
    if selectors:
        try:
            loc = scope.locator(", ".join(selectors))
            if await loc.count() > 0:
                logger.info("[FuzzyFind-L1] Found via attribute selector")
                if collector is not None:
                    collector.record_row_lookup(
                        "L1.attr",
                        outcome="success",
                        detail="tridrecord/flyid",
                        extra={"symbol": symbol},
                    )
                return loc.first, False
        except Exception as exc:
            logger.warning(f"[FuzzyFind-L1] Error: {exc}")

    async def _try_index(idx_value: Optional[int], label: str):
        if idx_value is None:
            return None
        try:
            idx = int(idx_value)
            if idx < 0:
                return None
            rows = scope.locator(f"{table_sel} tbody tr:not(.dataTables_empty)")
            row_count = await rows.count()
            if row_count <= 0:
                return None

            candidate_indexes: list[int] = []

            def _add_candidate(candidate: Optional[int]) -> None:
                if candidate is None:
                    return
                try:
                    normalized = int(candidate)
                except Exception:
                    return
                if normalized < 0 or normalized >= row_count or normalized in candidate_indexes:
                    return
                candidate_indexes.append(normalized)

            _add_candidate(idx)

            if label == "raw_row_order":
                current_page = await _datatable_current_page(scope, table_sel=table_sel)
                page_length = None
                try:
                    page_length = await scope.evaluate(
                        """
                        ([sel]) => {
                            const table = document.querySelector(sel);
                            const jq = window.jQuery || window.$;
                            if (table && jq && jq.fn && jq.fn.dataTable) {
                                try {
                                    const dt = jq(table).DataTable();
                                    if (dt && typeof dt.page === 'function' && typeof dt.page.info === 'function') {
                                        const info = dt.page.info();
                                        const len = Number.isFinite(info.length) ? info.length : null;
                                        if (Number.isFinite(len) && len > 0) return len;
                                        const end = Number.isFinite(info.end) ? info.end : null;
                                        const start = Number.isFinite(info.start) ? info.start : null;
                                        if (Number.isFinite(end) && Number.isFinite(start) && end > start) {
                                            return end - start;
                                        }
                                    }
                                } catch (e) {}
                            }
                            return null;
                        }
                        """,
                        [table_sel],
                    )
                except Exception:
                    page_length = None
                if not isinstance(page_length, int) or page_length <= 0:
                    page_length = max(row_count, 10)
                if current_page and current_page > 0:
                    _add_candidate(idx - ((current_page - 1) * page_length))
                if page_length > 0:
                    _add_candidate(idx % page_length)
                _add_candidate(idx % row_count)
                logger.info(
                    "[FuzzyFind-L1.5] raw_row_order=%s current_page=%s page_length=%s "
                    "row_count=%s candidates=%s",
                    idx,
                    current_page,
                    page_length,
                    row_count,
                    candidate_indexes,
                )
            elif label == "page_row_index":
                _add_candidate(idx % row_count)

            for candidate_idx in candidate_indexes:
                row_loc = rows.nth(candidate_idx)
                row_text = ""
                try:
                    row_text = await row_loc.inner_text(timeout=1200)
                except Exception:
                    pass
                if _match_text(row_text):
                    logger.info(f"[FuzzyFind-L1.5] Found via {label}={candidate_idx}")
                    if collector is not None:
                        collector.record_row_lookup(
                            f"L1.5.{label}",
                            outcome="success",
                            detail=f"idx={candidate_idx}; source={idx}",
                            extra={"symbol": symbol},
                        )
                    return row_loc
                logger.info(
                    f"[FuzzyFind-L1.5] {label} candidate={candidate_idx} "
                    f"(source={idx}) mismatch, will continue scanning."
                )
        except Exception as exc:
            logger.warning(f"[FuzzyFind-L1.5] Error on {label}: {exc}")
        return None

    indexed_row = await _try_index(raw_row_order, "raw_row_order")
    if indexed_row is not None:
        return indexed_row, False

    indexed_row = await _try_index(page_row_index, "page_row_index")
    if indexed_row is not None:
        return indexed_row, False

    async def _scan_rows_with_js(query_text: str) -> int:
        tokens = [
            _normalize(query_text),
            norm_symbol,
            _normalize(str(so_den or "")),
            _normalize(str(trich_yeu or "")),
            _normalize(str(agency or "")),
            _normalize(str(trid or "")),
            _normalize(str(flyid or "")),
        ]
        tokens = [t for t in tokens if t]
        required_symbol = norm_symbol
        required_so_den = _normalize(str(so_den or ""))
        required_agency = _normalize(str(agency or ""))
        return await scope.evaluate(
            """
            ([sel, tokens, requiredSymbol, requiredSoDen, requiredAgency]) => {
                const normalize = (value) => String(value || '')
                    .normalize('NFD')
                    .replace(/[\\u0300-\\u036f]/g, '')
                    .toLowerCase()
                    .replace(/[\\u2013\\u2014\\u2212\\u2010\\u2011]/g, '-')
                    .replace(/[\\s\\u00a0\\u200b\\u200c\\u200d\\ufeff]+/g, '')
                    .replace(/[^a-z0-9]+/g, '');
                const tbody = document.querySelector(sel + ' tbody');
                if (!tbody) return -1;
                const rows = tbody.querySelectorAll('tr');
                for (let i = 0; i < rows.length; i++) {
                    const row = rows[i];
                    const parts = [];
                    const attrs = row.attributes || [];
                    for (let j = 0; j < attrs.length; j++) {
                        parts.push(attrs[j].name + '=' + attrs[j].value);
                    }
                    const tds = row.querySelectorAll('td');
                    for (let j = 0; j < tds.length; j++) {
                        parts.push(tds[j].innerText || tds[j].textContent || '');
                        const links = tds[j].querySelectorAll('a, button, span');
                        for (let k = 0; k < links.length; k++) {
                            parts.push(links[k].innerText || links[k].textContent || '');
                            const href = links[k].getAttribute && links[k].getAttribute('href');
                            if (href) parts.push(href);
                            const title = links[k].getAttribute && links[k].getAttribute('title');
                            if (title) parts.push(title);
                            const onclick = links[k].getAttribute && links[k].getAttribute('onclick');
                            if (onclick) parts.push(onclick);
                        }
                    }
                    const blob = normalize(parts.join(' '));
                    if (requiredSymbol && requiredSoDen) {
                        if (blob.includes(requiredSymbol) && blob.includes(requiredSoDen) && (!requiredAgency || blob.includes(requiredAgency))) return i;
                        if (!requiredAgency && blob.includes(requiredSymbol) && blob.includes(requiredSoDen)) return i;
                        continue;
                    } else if (requiredSoDen && requiredAgency) {
                        if (blob.includes(requiredSoDen) && blob.includes(requiredAgency)) return i;
                        continue;
                    } else if (requiredSymbol && requiredAgency) {
                        if (blob.includes(requiredSymbol) && blob.includes(requiredAgency)) return i;
                        continue;
                    } else {
                        if (requiredSymbol && blob.includes(requiredSymbol)) return i;
                        if (requiredSoDen && blob.includes(requiredSoDen)) return i;
                        if (requiredAgency && blob.includes(requiredAgency)) return i;
                    }
                    for (const tok of tokens) {
                        if (tok && blob.includes(tok)) return i;
                    }
                }
                return -1;
            }
            """,
            [table_sel, tokens, required_symbol, required_so_den, required_agency],
        )

    try:
        idx = await _scan_rows_with_js(symbol)
        if idx >= 0:
            logger.info(f"[FuzzyFind-L2] Found at index {idx}")
            if collector is not None:
                collector.record_row_lookup(
                    "L2.js_scan",
                    outcome="success",
                    detail=f"idx={idx}",
                    extra={"symbol": symbol},
                )
            return scope.locator(f"{table_sel} tbody tr").nth(idx), False
    except Exception as exc:
        logger.warning(f"[FuzzyFind-L2] Error: {exc}")

    if not allow_search_trigger:
        logger.info("[FuzzyFind] skip L3 search trigger (allow_search_trigger=False).")
        return None, False

    for query in search_queries:
        logger.warning(f"[FuzzyFind-L3] '{symbol}' not found - trying search '{query[:80]}'...")
        search_applied = await _search_trigger(scope, query, table_sel=table_sel)
        if not search_applied:
            continue

        try:
            await scope.wait_for_function(
                f"""
                () => {{
                    const p = document.querySelector('{table_sel}_processing');
                    if (p && p.style.display !== 'none') return false;
                    const tb = document.querySelector('{table_sel} tbody');
                    if (!tb) return false;
                    return tb.querySelectorAll('tr:not(.dataTables_empty)').length > 0;
                }}
                """,
                timeout=8000,
            )
        except Exception:
            await asyncio.sleep(3)

        if selectors:
            try:
                loc = scope.locator(", ".join(selectors))
                if await loc.count() > 0:
                    logger.info("[FuzzyFind-L3->L1] Found via attribute selector")
                    return loc.first, search_applied
            except Exception:
                pass

        indexed_row = await _try_index(raw_row_order, "raw_row_order")
        if indexed_row is not None:
            return indexed_row, search_applied

        indexed_row = await _try_index(page_row_index, "page_row_index")
        if indexed_row is not None:
            return indexed_row, search_applied

        try:
            idx = await _scan_rows_with_js(query)
            if idx >= 0:
                logger.info(f"[FuzzyFind-L3->L2] Found after search at index {idx}")
                if collector is not None:
                    collector.record_row_lookup(
                        "L3.search",
                        outcome="success",
                        detail=f"query={query[:120]}; idx={idx}",
                        extra={"symbol": symbol},
                    )
                return (
                    scope.locator(f"{table_sel} tbody tr:not(.dataTables_empty)").nth(idx),
                    search_applied,
                )
        except Exception as exc:
            logger.error(f"[FuzzyFind-L3->L2] Error: {exc}")

        await _clear_search(scope, table_sel=table_sel)

    logger.error(f"[FuzzyFind] All fallback layers failed. symbol='{symbol}' norm='{norm_symbol}'")
    if collector is not None:
        collector.record_row_lookup(
            "all_layers",
            outcome="failure",
            detail=f"symbol={symbol}; norm={norm_symbol}",
            extra={"symbol": symbol, "so_den": so_den or "", "page_row_index": page_row_index},
        )
    return None, False


# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â
# SECTION 5 Ã¢â‚¬â€ TÃ¡ÂºÂ¦NG 4: DOWNLOAD EVENT LAYER
# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â


async def _click_download_btn(popup_scope, actual_page: Page) -> bool:
    """
    TÃ¡ÂºÂ§ng 2+4 Ã‚Â· DOM + Download Ã¢â‚¬â€ tÃƒÂ¬m vÃƒÂ  click nÃƒÂºt tÃ¡ÂºÂ£i xuyÃƒÂªn qua iframe PDF.

    STC cÃƒÂ³ 2 loÃ¡ÂºÂ¡i nÃƒÂºt Ã¡Â»Å¸ 2 DOM context:
    [LoÃ¡ÂºÂ¡i 1] "NÃƒÂ©n vÃƒÂ  tÃ¡ÂºÂ£i tÃ¡ÂºÂ¥t cÃ¡ÂºÂ£" Ã¢â‚¬â€ trong popup jQuery UI (cÃƒÂ¹ng Document)
    [LoÃ¡ÂºÂ¡i 2] Icon download trong PDF.js viewer Ã¢â‚¬â€ trong <iframe> (Document riÃƒÂªng)

    QuÃƒÂ©t: popup Ã¢â€ â€™ actual_page Ã¢â€ â€™ tÃ¡ÂºÂ¥t cÃ¡ÂºÂ£ frames.
    force=True: bÃ¡Â»Â qua scroll-position actionability check.
    """
    direct_selectors = [
        "#download",
        "button#download",
        "#secondaryDownload",
        "[title='Download']",
        "[title='TÃ¡ÂºÂ£i xuÃ¡Â»â€˜ng']",
        "[title='TÃ¡ÂºÂ£i vÃ¡Â»Â']",
        "[aria-label='Download']",
        "a:has(i.fa-download)",
        "button:has(i.fa-download)",
        "a[href*='download']",
        "button:has-text('TÃ¡ÂºÂ£i xuÃ¡Â»â€˜ng')",
        "button:has-text('TÃ¡ÂºÂ£i vÃ¡Â»Â')",
        "a[title*='TÃ¡ÂºÂ£i']",
        "a[href$='.pdf']",
        "a[href*='.pdf']",
        "a[href$='.doc']",
        "a[href*='.doc']",
        "a[href$='.docx']",
        "a[href*='.docx']",
        "a[href$='.xls']",
        "a[href*='.xls']",
        "a[href$='.xlsx']",
        "a[href*='.xlsx']",
    ]
    attachment_selectors = [
        "a:has-text('.pdf')",
        "a[title*='.pdf']",
        "a[onclick*='.pdf']",
        "a:has-text('.doc')",
        "a[title*='.doc']",
        "a[onclick*='.doc']",
        "a:has-text('.docx')",
        "a[title*='.docx']",
        "a[onclick*='.docx']",
        "a:has-text('.xls')",
        "a[title*='.xls']",
        "a[onclick*='.xls']",
        "a:has-text('.xlsx')",
        "a[title*='.xlsx']",
        "a[onclick*='.xlsx']",
        "a:has-text('Scan_')",
        "a:has-text('scan_')",
    ]
    archive_selectors = [
        "button:has-text('NÃƒÂ©n vÃƒÂ  tÃ¡ÂºÂ£i tÃ¡ÂºÂ¥t cÃ¡ÂºÂ£')",
        "a:has-text('NÃƒÂ©n vÃƒÂ  tÃ¡ÂºÂ£i tÃ¡ÂºÂ¥t cÃ¡ÂºÂ£')",
        "button:has-text('NÃƒÂ©n vÃƒÂ  tÃ¡ÂºÂ£i')",
        "a:has-text('NÃƒÂ©n vÃƒÂ  tÃ¡ÂºÂ£i')",
        "a[href$='.zip']",
        "a[href$='.rar']",
    ]

    seen: set = set()
    scopes = []
    for s in [popup_scope, actual_page, *actual_page.frames]:
        if id(s) not in seen:
            scopes.append(s)
            seen.add(id(s))

    async def _try_click(selectors: list[str]) -> bool:
        for scope in scopes:
            try:
                for sel in selectors:
                    for btn in await scope.locator(sel).all():
                        if await btn.is_visible(timeout=300):
                            await btn.click(force=True)
                            logger.info(f"[DownloadBtn] Click success: {sel}")
                            return True
            except Exception:
                continue
        return False

    if await _try_click(direct_selectors):
        return True

    # Fallback 3: mÃ¡Â»Å¸ tÃ¡Â»Â«ng file PDF Ã„â€˜ÃƒÂ­nh kÃƒÂ¨m rÃ¡Â»â€œi quay lÃ¡ÂºÂ¡i tÃƒÂ¬m nÃƒÂºt tÃ¡ÂºÂ£i cÃ¡Â»Â§a viewer.
    try:
        for sel in attachment_selectors:
            loc = popup_scope.locator(sel).first
            if await loc.count() > 0 and await loc.is_visible(timeout=500):
                await loc.click(force=True)
                await asyncio.sleep(1.0)
                break
    except Exception:
        pass

    if await _try_click(direct_selectors):
        return True

    if await _try_click(archive_selectors):
        return True

    # Last-resort JS heuristic for legacy popup controls rendered via inline onclick.
    for scope in scopes:
        try:
            clicked = await scope.evaluate("""
                () => {
                    const nodes = Array.from(document.querySelectorAll(
                        "a, button, span, div[onclick], a[onclick], button[onclick], [href]"
                    ));
                    const rank = (n) => {
                        const text = String(n.innerText || n.textContent || n.value || "").toLowerCase();
                        const title = String((n.getAttribute && n.getAttribute("title")) || "").toLowerCase();
                        const onclick = String((n.getAttribute && n.getAttribute("onclick")) || "").toLowerCase();
                        const href = String((n.getAttribute && n.getAttribute("href")) || "").toLowerCase();
                        const blob = [text, title, onclick, href].join(" ");
                        let score = 0;
                        if (/download|filedownload|getfile|taifile|tai ve|tai xuong|pdf|doc|docx|xls|xlsx|zip|rar/.test(blob)) score += 2;
                        if (/nen va tai|tai tat ca|download all/.test(blob)) score += 1;
                        if (n.closest && n.closest(".modal, .ui-dialog, .popup, #popup, #dialog")) score += 1;
                        return score;
                    };
                    nodes.sort((a, b) => rank(b) - rank(a));
                    for (const n of nodes) {
                        if (rank(n) <= 0) continue;
                        const rect = n.getBoundingClientRect();
                        if (rect.width <= 0 || rect.height <= 0) continue;
                        n.click();
                        return true;
                    }
                    return false;
                }
                """)
            if clicked:
                logger.info("[DownloadBtn] JS heuristic click success")
                return True
        except Exception:
            continue

    return False


def _download_ext_from_content_type(content_type: str) -> str:
    content_type = (content_type or "").split(";", 1)[0].strip().lower()
    return {
        "application/pdf": ".pdf",
        "application/zip": ".zip",
        "application/x-zip-compressed": ".zip",
        "application/msword": ".doc",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document": ".docx",
        "application/vnd.ms-excel": ".xls",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": ".xlsx",
    }.get(content_type, "")


def _filename_from_content_disposition(value: str) -> str:
    value = value or ""
    match = re.search(r"filename\*=UTF-8''([^;]+)", value, flags=re.I)
    if match:
        return unquote(match.group(1).strip().strip('"'))
    match = re.search(r'filename="?([^";]+)"?', value, flags=re.I)
    if match:
        return unquote(match.group(1).strip())
    return ""


def _candidate_download_urls_from_text(text: str, base_url: str) -> list[str]:
    """Extract likely file/download URLs from href/src/onclick chunks."""
    if not text:
        return []
    candidates: list[str] = []
    patterns = [
        r"""(?:"|')([^"']+\.(?:pdf|doc|docx|xls|xlsx|zip|rar)(?:\?[^"']*)?)(?:"|')""",
        r"""(?:"|')([^"']*(?:download|Download|GetFile|FileDownload|TaiFile|downloadfile)[^"']*)(?:"|')""",
    ]
    for pattern in patterns:
        for match in re.finditer(pattern, text, flags=re.I):
            raw = (match.group(1) or "").strip()
            if not raw or raw.startswith(("javascript:", "blob:", "data:", "#")):
                continue
            candidates.append(urljoin(base_url, raw))
    return candidates


async def _collect_popup_download_urls(popup_scope, actual_page: Page) -> list[str]:
    """Find direct file endpoints before using fragile PDF-viewer buttons."""
    base_url = getattr(actual_page, "url", "") or ""
    raw_items: list[str] = []

    try:
        raw_items.extend(await popup_scope.evaluate("""
                (root) => {
                    const out = [];
                    const nodes = root.querySelectorAll('a, iframe, embed, object, source, button, input, [onclick], [data-url], [data-href], [data-file]');
                    for (const el of nodes) {
                        for (const attr of ['href', 'src', 'data', 'formaction', 'onclick', 'title', 'data-url', 'data-href', 'data-file', 'data-src', 'value']) {
                            const v = el.getAttribute && el.getAttribute(attr);
                            if (v) out.push(v);
                        }
                        if (el.outerHTML && /download|GetFile|FileDownload|TaiFile|downloadfile|pdf|doc|xls|zip/i.test(el.outerHTML)) {
                            out.push(el.outerHTML.slice(0, 1000));
                        }
                    }
                    return out;
                }
                """))
    except Exception:
        pass

    for frame in getattr(actual_page, "frames", []) or []:
        try:
            if frame.url:
                raw_items.append(frame.url)
        except Exception:
            pass

    urls: list[str] = []
    for raw in raw_items:
        raw = str(raw or "").strip()
        if not raw:
            continue
        direct = raw
        parsed = urlparse(raw)
        if parsed.scheme in {"blob", "data", "javascript"}:
            continue
        if parsed.query:
            params = parse_qs(parsed.query)
            for key in ("file", "url", "src", "path", "u"):
                for value in params.get(key, []):
                    if value:
                        urls.append(urljoin(base_url, unquote(value)))
        urls.extend(_candidate_download_urls_from_text(raw, base_url))
        if re.search(r"\.(pdf|docx?|xlsx?|zip|rar)(?:$|\?)", direct, flags=re.I) or re.search(
            r"download|GetFile|FileDownload|TaiFile|downloadfile", direct, flags=re.I
        ):
            urls.append(urljoin(base_url, direct))

    seen: set[str] = set()
    ordered: list[str] = []
    for url in urls:
        url = url.strip()
        if not url or url in seen:
            continue
        if urlparse(url).scheme not in {"http", "https"}:
            continue
        seen.add(url)
        ordered.append(url)
    return ordered


async def _try_direct_popup_download(
    popup_scope,
    actual_page: Page,
    download_dir: str,
    target_folder: Optional[str],
    target_base: Optional[str],
    collector: Optional[CollectionBehaviorBot],
    row: Optional[dict],
    strategy: str,
) -> tuple[bool, Optional[str], Optional[str]]:
    start_time = time.time()
    urls = await _collect_popup_download_urls(popup_scope, actual_page)
    if not urls:
        return False, None, "no direct URL candidate"

    logger.info("[DirectDownload] candidates=%s", len(urls))
    for idx, url in enumerate(urls[:8], 1):
        try:
            response = await actual_page.context.request.get(url, timeout=20000)
            if not response.ok:
                logger.info(
                    "[DirectDownload] skip %s/%s status=%s url=%s",
                    idx,
                    len(urls),
                    response.status,
                    url[:160],
                )
                continue
            headers = {str(k).lower(): str(v) for k, v in response.headers.items()}
            content_type = headers.get("content-type", "")
            if "text/html" in content_type.lower():
                logger.info("[DirectDownload] skip html response url=%s", url[:160])
                continue
            body = await response.body()
            if not body:
                continue
            cd_name = _filename_from_content_disposition(headers.get("content-disposition", ""))
            raw_name = cd_name or os.path.basename(urlparse(url).path) or "download"
            ext = (
                os.path.splitext(raw_name)[1]
                or _download_ext_from_content_type(content_type)
                or ".pdf"
            )
            if target_folder and target_base:
                os.makedirs(target_folder, exist_ok=True)
                path = _build_unique_path(target_folder, target_base, ext)
            else:
                os.makedirs(download_dir, exist_ok=True)
                path = os.path.join(
                    download_dir, _safe_download_filename(raw_name, default_ext=ext)
                )
            with open(path, "wb") as f:
                f.write(body)
            if os.path.getsize(path) <= 0:
                continue
            size_kb = os.path.getsize(path) / 1024
            logger.info("[DirectDownload] Success: %s (%.1f KB)", os.path.basename(path), size_kb)
            if collector is not None:
                collector.record_download(
                    strategy,
                    outcome="success",
                    detail=f"direct_url; file={os.path.basename(path)}; size_kb={size_kb:.1f}",
                    duration=time.time() - start_time,
                    extra={
                        "record_id": (row or {}).get("Record_ID", ""),
                        "saved_path": os.path.abspath(path),
                        "url": url[:500],
                    },
                )
            return True, path, None
        except Exception as exc:
            logger.info("[DirectDownload] candidate failed url=%s err=%s", url[:160], exc)

    return False, None, f"direct URL candidates failed ({len(urls)})"


async def _click_download_btn_v2(
    popup_scope,
    actual_page: Page,
    mode: str = "main",
    attachment_count: int = 0,
    download_strategy: str = "legacy",
) -> bool:
    """
    Download selector strategy:
    - single file: prefer direct download controls
    - multi-file: prefer first attachment/trÃƒÂ­ch yÃ¡ÂºÂ¿u, then direct controls
    - bundle mode: prefer "NÃƒÂ©n vÃƒÂ  tÃ¡ÂºÂ£i tÃ¡ÂºÂ¥t cÃ¡ÂºÂ£"
    """
    primary_selectors = [
        "#download",
        "button#download",
        "#secondaryDownload",
        "[title='Download']",
        "[title='TÃ¡ÂºÂ£i xuÃ¡Â»â€˜ng']",
        "[title='TÃ¡ÂºÂ£i vÃ¡Â»Â']",
        "[aria-label='Download']",
        "a:has(i.fa-download)",
        "button:has(i.fa-download)",
        "button:has-text('TÃ¡ÂºÂ£i xuÃ¡Â»â€˜ng')",
        "button:has-text('TÃ¡ÂºÂ£i vÃ¡Â»Â')",
        "a[title*='TÃ¡ÂºÂ£i']",
    ]
    if download_strategy == "new_portal":
        # NEW PORTAL has broad onclick/download controls for zip-all and workflow buttons.
        # Keep viewer/direct-file controls ahead of file spans, and leave bundle selectors
        # only for explicit bundle mode so individual-download flow cannot save a wrong zip.
        primary_selectors = list(
            dict.fromkeys(
                [
                    *primary_selectors,
                    "span.download[onclick*='downloadFileAttach(']",
                    "span.download[onclick*='filedownload(']",
                    "span[onclick*='downloadFileAttach(']",
                    "span[onclick*='filedownload(']",
                    "a[onclick*='downloadFileAttach(']",
                    "a[onclick*='filedownload(']",
                ]
            )
        )

    link_selectors = [
        "a[href$='.pdf']",
        "a[href*='.pdf']",
        "a[href$='.doc']",
        "a[href*='.doc']",
        "a[href$='.docx']",
        "a[href*='.docx']",
        "a[href$='.xls']",
        "a[href*='.xls']",
        "a[href$='.xlsx']",
        "a[href*='.xlsx']",
        "a[href*='download']",
    ]
    attachment_selectors = [
        "a:has-text('.pdf')",
        "a[title*='.pdf']",
        "a[onclick*='.pdf']",
        "a:has-text('.doc')",
        "a[title*='.doc']",
        "a[onclick*='.doc']",
        "a:has-text('.docx')",
        "a[title*='.docx']",
        "a[onclick*='.docx']",
        "a:has-text('.xls')",
        "a[title*='.xls']",
        "a[onclick*='.xls']",
        "a:has-text('.xlsx')",
        "a[title*='.xlsx']",
        "a[onclick*='.xlsx']",
        "a:has-text('Scan_')",
        "a:has-text('scan_')",
    ]
    archive_selectors = [
        "button:has-text('NÃƒÂ©n vÃƒÂ  tÃ¡ÂºÂ£i tÃ¡ÂºÂ¥t cÃ¡ÂºÂ£')",
        "a:has-text('NÃƒÂ©n vÃƒÂ  tÃ¡ÂºÂ£i tÃ¡ÂºÂ¥t cÃ¡ÂºÂ£')",
        "button:has-text('NÃƒÂ©n vÃƒÂ  tÃ¡ÂºÂ£i')",
        "a:has-text('NÃƒÂ©n vÃƒÂ  tÃ¡ÂºÂ£i')",
        "a[href$='.zip']",
        "a[href$='.rar']",
    ]

    cache_key = f"{download_strategy}:{'bundle' if mode == 'bundle' else 'main'}"
    cached_selector = getattr(_click_download_btn_v2, "_selector_cache", {}).get(cache_key)

    def _ordered(selectors: list[str]) -> list[str]:
        ordered: list[str] = []
        if cached_selector and cached_selector in selectors:
            ordered.append(cached_selector)
        for selector in selectors:
            if selector not in ordered:
                ordered.append(selector)
        return ordered

    seen: set = set()
    scopes = []
    for s in [popup_scope, actual_page, *actual_page.frames]:
        if id(s) not in seen:
            scopes.append(s)
            seen.add(id(s))

    async def _try_click(selectors: list[str]) -> bool:
        for scope in scopes:
            try:
                for sel in _ordered(selectors):
                    loc = scope.locator(sel)
                    count = await loc.count()
                    if count <= 0:
                        continue
                    for idx in range(min(count, 3)):
                        btn = loc.nth(idx)
                        if await btn.is_visible(timeout=120):
                            await btn.click(force=True)
                            cache = getattr(_click_download_btn_v2, "_selector_cache", {})
                            cache[cache_key] = sel
                            setattr(_click_download_btn_v2, "_selector_cache", cache)
                            logger.info(
                                f"[DownloadBtn] Click success mode={mode} "
                                f"attachments={attachment_count} sel={sel} idx={idx}"
                            )
                            return True
            except Exception:
                continue
        return False

    if mode == "bundle":
        if await _try_click(archive_selectors):
            return True
        if await _try_click(primary_selectors):
            return True
        if await _try_click(link_selectors):
            return True
        return False

    if attachment_count > 1:
        if await _try_click(attachment_selectors):
            return True
        if await _try_click(primary_selectors):
            return True
        if await _try_click(link_selectors):
            return True
        if download_strategy != "new_portal" and await _try_click(archive_selectors):
            return True
        return False

    if await _try_click(primary_selectors):
        return True
    if await _try_click(attachment_selectors):
        return True
    if await _try_click(link_selectors):
        return True
    if download_strategy != "new_portal" and await _try_click(archive_selectors):
        return True
    return False


async def _wait_for_download(
    actual_page: Page,
    trigger_fn,
    download_dir: str,
    timeout_s: float = 300.0,
    target_folder: Optional[str] = None,
    target_base: Optional[str] = None,
    collector: Optional[CollectionBehaviorBot] = None,
    row: Optional[dict] = None,
    strategy: str = "main",
) -> tuple[bool, Optional[str], Optional[str]]:
    """
    TÃ¡ÂºÂ§ng 4 Ã‚Â· Download Event Layer Ã¢â‚¬â€ bÃ¡ÂºÂ¯t file bÃ¡ÂºÂ±ng asyncio.Event (event-driven).

    VÃ¡ÂºÂ¤N Ã„ÂÃ¡Â»â‚¬ (BUG-1): expect_download(timeout=120000) throw TimeoutError TÃ¡Â»Âª BÃƒÅ N
    TRONG context manager Ã¢â€ â€™ cleanup khÃƒÂ´ng chÃ¡ÂºÂ¡y Ã¢â€ â€™ zombie popup Ã¢â€ â€™ iteration fail.

    VÃ¡ÂºÂ«n dÃƒÂ¹ng event cÃ¡Â»Â§a Playwright nhÃ†Â°ng ghi thÃ¡ÂºÂ³ng ra path cuÃ¡Â»â€˜i cÃƒÂ¹ng nÃ¡ÂºÂ¿u caller
    Ã„â€˜ÃƒÂ£ chuÃ¡ÂºÂ©n bÃ¡Â»â€¹ Ã„â€˜Ã†Â°Ã¡Â»Â£c folder/base name. CÃƒÂ¡ch nÃƒÂ y bÃ¡Â»Â bÃ†Â°Ã¡Â»â€ºc save tÃ¡ÂºÂ¡m rÃ¡Â»â€œi move lÃ¡ÂºÂ¡i.

    Returns: (success, final_path, error_message)
    """
    start_time = time.time()
    dl_event = asyncio.Event()
    response_event = asyncio.Event()
    dl_holder: dict = {}
    response_holder: dict = {}

    def _on_dl(dl: Download) -> None:
        dl_holder["obj"] = dl
        dl_event.set()

    def _is_file_response(response) -> bool:
        try:
            if int(getattr(response, "status", 0) or 0) >= 400:
                return False
            headers = {str(k).lower(): str(v) for k, v in response.headers.items()}
            content_type = headers.get("content-type", "").lower()
            disposition = headers.get("content-disposition", "").lower()
            url = str(getattr(response, "url", "") or "")
            if "text/html" in content_type or "application/json" in content_type:
                return False
            if "attachment" in disposition or "filename" in disposition:
                return True
            if any(
                marker in content_type
                for marker in (
                    "application/pdf",
                    "application/zip",
                    "application/octet-stream",
                    "application/msword",
                    "officedocument",
                    "application/vnd.ms-excel",
                )
            ):
                return True
            return bool(re.search(r"\.(pdf|docx?|xlsx?|zip|rar)(?:$|\?)", url, flags=re.I))
        except Exception:
            return False

    def _on_response(response) -> None:
        if response_event.is_set():
            return
        if _is_file_response(response):
            response_holder["obj"] = response
            response_event.set()

    registered_pages: list[Page] = []
    registered_page_ids: set[int] = set()
    context = None

    def _register_download_page(page: Page) -> None:
        if page is None or id(page) in registered_page_ids:
            return
        try:
            page.on("download", _on_dl)
            page.on("response", _on_response)
            registered_pages.append(page)
            registered_page_ids.add(id(page))
        except Exception:
            pass

    def _on_context_page(page: Page) -> None:
        _register_download_page(page)

    try:
        context = actual_page.context
        for page in list(getattr(context, "pages", []) or []):
            _register_download_page(page)
        context.on("page", _on_context_page)
    except Exception:
        _register_download_page(actual_page)

    try:
        default_event_timeout = min(float(timeout_s), 25.0)
        policy = {}
        if collector is not None and hasattr(collector, "recommended_download_policy"):
            try:
                policy = collector.recommended_download_policy(
                    default_event_timeout=default_event_timeout,
                    default_attempts=3,
                )
            except Exception as exc:
                logger.info("[BehaviorPolicy] download policy unavailable: %s", exc)
                policy = {}
        event_timeout_s = float(
            policy.get("event_timeout", default_event_timeout) or default_event_timeout
        )
        max_attempts = int(policy.get("max_attempts", 3) or 3)
        retry_cooldown = float(policy.get("retry_cooldown", 1.0) or 1.0)
        latency_snapshot = _runtime_web_latency_snapshot()
        web_p75 = float(latency_snapshot.get("p75", 0.0) or 0.0)
        web_avg = float(latency_snapshot.get("avg", 0.0) or 0.0)
        if web_p75 >= 2.5:
            event_timeout_s = max(event_timeout_s, min(45.0, event_timeout_s * 1.25 + 2.0))
            max_attempts = max(max_attempts, 4)
            retry_cooldown = max(retry_cooldown, 1.4)
        if web_p75 >= 4.0:
            event_timeout_s = max(event_timeout_s, min(50.0, event_timeout_s * 1.35 + 3.0))
            max_attempts = max(max_attempts, 5)
            retry_cooldown = max(retry_cooldown, 1.8)
        if strategy == "new_portal_main":
            event_timeout_s = min(event_timeout_s, 16.0)
            max_attempts = max(3, min(max_attempts, 5))
            retry_cooldown = min(retry_cooldown, 0.5)
        if strategy == "new_portal_item":
            event_timeout_s = min(event_timeout_s, 18.0)
            max_attempts = max(3, min(max_attempts, 5))
            retry_cooldown = min(retry_cooldown, 0.35)
        if strategy == "bundle":
            max_attempts = max(2, min(max_attempts, 4))
        max_attempts = max(1, min(max_attempts, 6))
        logger.info(
            "[BehaviorPolicy] download strategy=%s timeout=%.1fs attempts=%s cooldown=%.1fs web_latency(avg=%.2fs,p75=%.2fs,n=%s) %s",
            strategy,
            event_timeout_s,
            max_attempts,
            retry_cooldown,
            web_avg,
            web_p75,
            latency_snapshot.get("count", 0),
            policy.get("reason", "default policy"),
        )
        done = set()
        for attempt in range(1, max_attempts + 1):
            attempt_started = time.monotonic()
            if not await trigger_fn():
                if collector is not None:
                    collector.record_download(
                        strategy,
                        outcome="failure",
                        detail="trigger_fn returned False",
                        duration=time.time() - start_time,
                        extra={
                            "record_id": (row or {}).get("Record_ID", ""),
                            "target_folder": target_folder or "",
                            "target_base": target_base or "",
                            "attempt": attempt,
                        },
                    )
                return (
                    False,
                    None,
                    "Could not find the download button in the popup or PDF iframe.",
                )

            logger.info(
                f"[DownloadEngine] Clicked attempt {attempt}/{max_attempts} - "
                f"waiting for browser download event "
                f"(max {event_timeout_s}s; configured {timeout_s}s)..."
            )
            dl_task = asyncio.create_task(dl_event.wait())
            response_task = asyncio.create_task(response_event.wait())
            done, pending = await asyncio.wait(
                {dl_task, response_task},
                timeout=event_timeout_s,
                return_when=asyncio.FIRST_COMPLETED,
            )
            for task in pending:
                task.cancel()
            if done:
                signal = "download_event" if dl_task in done else "network_response"
                wait_elapsed_s = time.monotonic() - attempt_started
                logger.info(
                    "[DownloadLatency] strategy=%s attempt=%s/%s signal=%s wait_elapsed=%.2fs",
                    strategy,
                    attempt,
                    max_attempts,
                    signal,
                    wait_elapsed_s,
                )
                try:
                    update_status_context(
                        extras={
                            "download_wait_text": f"{wait_elapsed_s:.1f}s",
                            "download_signal": signal,
                        }
                    )
                except Exception:
                    pass
                break
            wait_elapsed_s = time.monotonic() - attempt_started
            logger.warning(
                "[DownloadLatency] strategy=%s attempt=%s/%s timed_out_after=%.2fs (event_timeout=%.2fs)",
                strategy,
                attempt,
                max_attempts,
                wait_elapsed_s,
                event_timeout_s,
            )
            try:
                update_status_context(
                    extras={
                        "download_wait_text": f"{wait_elapsed_s:.1f}s",
                        "download_signal": "timeout",
                    }
                )
            except Exception:
                pass
            if attempt < max_attempts:
                logger.warning(
                    "[DownloadEngine] Silent click timeout after %.1fs on attempt %s/%s; retrying with behavior policy.",
                    event_timeout_s,
                    attempt,
                    max_attempts,
                )
                await asyncio.sleep(retry_cooldown)

        if not done:
            raise asyncio.TimeoutError()

        if dl_event.is_set():
            dl: Download = dl_holder["obj"]
            raw_fname = dl.suggested_filename or "download.pdf"
            fname = _safe_download_filename(
                raw_fname,
                default_ext=os.path.splitext(raw_fname)[1] or ".pdf",
            )
            ext = os.path.splitext(fname)[1] or ".pdf"
            path, save_mode = _choose_download_capture_path(
                download_dir=download_dir,
                raw_fname=fname,
                ext=ext,
                target_folder=target_folder,
                target_base=target_base,
            )
            await dl.save_as(path)
            engine_source = "download event"
        else:
            response = response_holder["obj"]
            headers = {str(k).lower(): str(v) for k, v in response.headers.items()}
            cd_name = _filename_from_content_disposition(headers.get("content-disposition", ""))
            content_type = headers.get("content-type", "")
            raw_fname = cd_name or os.path.basename(urlparse(str(response.url)).path) or "download"
            ext = (
                os.path.splitext(raw_fname)[1]
                or _download_ext_from_content_type(content_type)
                or ".pdf"
            )
            fname = _safe_download_filename(raw_fname, default_ext=ext)
            path, save_mode = _choose_download_capture_path(
                download_dir=download_dir,
                raw_fname=fname,
                ext=ext,
                target_folder=target_folder,
                target_base=target_base,
            )
            body = await response.body()
            with open(path, "wb") as f:
                f.write(body)
            engine_source = "network response"

        if not os.path.exists(path) or os.path.getsize(path) == 0:
            if collector is not None:
                collector.record_download(
                    strategy,
                    outcome="failure",
                    detail=f"empty file after save: {path}",
                    duration=time.time() - start_time,
                    extra={
                        "record_id": (row or {}).get("Record_ID", ""),
                        "target_folder": target_folder or "",
                        "target_base": target_base or "",
                    },
                )
            return False, None, f"Empty file after save: {path}"

        size_kb = os.path.getsize(path) / 1024
        logger.info(
            f"[DownloadEngine] Success via {engine_source}: {os.path.basename(path)} "
            f"({size_kb:.1f} KB) mode={save_mode}"
        )
        if collector is not None:
            collector.record_download(
                strategy,
                outcome="success",
                detail=f"{engine_source}; file={os.path.basename(path)}; size_kb={size_kb:.1f}",
                duration=time.time() - start_time,
                extra={
                    "record_id": (row or {}).get("Record_ID", ""),
                    "saved_path": os.path.abspath(path),
                    "target_folder": target_folder or "",
                    "target_base": target_base or "",
                },
            )
        return True, path, None

    except asyncio.TimeoutError:
        latency_snapshot = _runtime_web_latency_snapshot()
        web_p75 = float(latency_snapshot.get("p75", 0.0) or 0.0)
        web_hint = "web_slow" if web_p75 >= 2.5 else "code_or_selector"
        if collector is not None:
            collector.record_download(
                strategy,
                outcome="failure",
                detail=f"timeout after {min(float(timeout_s), 25.0)}s",
                duration=time.time() - start_time,
                extra={
                    "record_id": (row or {}).get("Record_ID", ""),
                    "target_folder": target_folder or "",
                    "target_base": target_base or "",
                },
            )
        return (
            False,
            None,
            (
                f"Browser did not emit a download event after {min(float(timeout_s), 25.0)}s "
                f"(hint={web_hint}, web_p75={web_p75:.2f}s)."
            ),
        )
    except Exception as e:
        if collector is not None:
            collector.record_download(
                strategy,
                outcome="failure",
                detail=str(e),
                duration=time.time() - start_time,
                extra={
                    "record_id": (row or {}).get("Record_ID", ""),
                    "target_folder": target_folder or "",
                    "target_base": target_base or "",
                },
            )
        return False, None, str(e)
    finally:
        for page in registered_pages:
            try:
                page.remove_listener("download", _on_dl)
            except Exception:
                pass
            try:
                page.remove_listener("response", _on_response)
            except Exception:
                pass
        if context is not None:
            try:
                context.remove_listener("page", _on_context_page)
            except Exception:
                pass


# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â
# SECTION 6 Ã¢â‚¬â€ ORCHESTRATOR: PAGE vs FRAME + PROCESS DOCUMENT
# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â


async def _resolve_data_frame(page: Page, table_sel: str = "#dt_basic"):
    """
    TÃ¡ÂºÂ§ng 2 Ã‚Â· DOM Ã¢â‚¬â€ tÃƒÂ¬m Frame chÃ¡Â»Â©a DataTable mÃƒÂ  KHÃƒâ€NG overwrite biÃ¡ÂºÂ¿n page.

    VÃ¡ÂºÂ¤N Ã„ÂÃ¡Â»â‚¬ (BUG-3) trong IT cÃ…Â©: `for f in frames: page = f`
    Ã¢â€ â€™ page bÃ¡Â»â€¹ overwrite thÃƒÂ nh Frame Ã¢â€ â€™ download event silent fail
    (Frame khÃƒÂ´ng cÃƒÂ³ .on("download")).

    NGUYÃƒÅ N TÃ¡ÂºÂ®C: actual_page (Page) vÃƒÂ  data_frame (Frame | Page)
    KHÃƒâ€NG BAO GIÃ¡Â»Å“ Ã„â€˜Ã†Â°Ã¡Â»Â£c gÃƒÂ¡n cho nhau.
    """
    selectors = (
        table_sel,
        f"{table_sel}_wrapper",
        f"{table_sel}_info",
        ".dataTables_wrapper",
        ".dataTables_info",
        f"{table_sel} tbody tr",
    )

    async def _scope_matches(scope_obj) -> bool:
        if scope_obj is None:
            return False
        try:
            return bool(
                await asyncio.wait_for(
                    scope_obj.evaluate(
                        """(selectorList) => {
                            const q = (sel) => {
                                try { return document.querySelector(sel); } catch (e) { return null; }
                            };
                            return selectorList.some((sel) => !!q(sel));
                        }""",
                        list(selectors),
                    ),
                    timeout=0.9,
                )
            )
        except Exception:
            return False

    try:
        page = await _get_live_page(page.context, page)
    except Exception:
        pass
    if await _scope_matches(page):
        return page
    for frame in getattr(page, "frames", []):
        if await _scope_matches(frame):
            logger.info(f"[ResolveFrame] DataTable trong frame: {frame.url}")
            return frame
    try:
        if await asyncio.wait_for(_portal_text_ready(page), timeout=2.0):
            return page
    except Exception:
        pass
    return page


def _build_new_portal_inbox_url(page: Page) -> str:
    """Build the known-good legacy inbox URL for the current portal origin."""
    try:
        current_url = str(getattr(page, "url", "") or "").strip()
    except Exception:
        current_url = ""
    parsed = urlparse(current_url or "https://qlvb.tphcm.gov.vn/qlvbdh/main")
    scheme = (parsed.scheme or "").lower()
    host = (parsed.netloc or "").strip()
    if scheme not in {"http", "https"} or not host:
        origin = "https://qlvb.tphcm.gov.vn"
    else:
        origin = f"{scheme}://{host}"
    return (
        f"{origin}/qlvbdh/main"
        "?IzL1Dx9w5BxmCEtw5A9c6Bnb=CEt1CzAwJyHx4yjbTq9vCBtuTt9fCcPbUo.."
        "&IyLlCc5f5w5fCES.=DBny4Y9y4B1V4ctk3yPbCY9aDz5Y3yPbCY9fCcPbUo.."
        "&CBAkTA9f5o..=m2766"
        "&4c9lTFLwDctm=2"
        "&6yXl=VAN_BAN_DEN_CA_NHAN"
        "&Cc9m=20"
        "&Cc9w6B1V6Ebk6FPeTBLy4W..=TM"
        "&TFbm5B5xCcLw6B9k=0"
    )


async def _kick_new_portal_inbox_runtime(page: Page) -> str:
    """Try in-page inbox loaders when direct navigation still lands on shell content."""
    if not _browser_alive(page):
        return ""
    try:
        if await asyncio.wait_for(_portal_text_ready(page), timeout=2.0):
            logger.info("[PortalMenu] inbox already text-ready; skip runtime kick.")
            return "already_text_ready"
    except Exception:
        pass

    runtime_openers = [
        """() => {
            try {
                if (typeof showListVBTK === 'function') {
                    showListVBTK('VAN_BAN_DEN_CA_NHAN&nop=20', 'THONGKEVANBAN', 'm10588');
                    return 'showListVBTK_personal';
                }
            } catch (e) {}
            return '';
        }""",
        """() => {
            try {
                if (typeof showListVanBanByThongKe === 'function') {
                    showListVanBanByThongKe('VBDEN_CHUAXULY', 'THONGKEVANBAN');
                    return 'showListVanBanByThongKe';
                }
            } catch (e) {}
            return '';
        }""",
    ]

    for js in runtime_openers:
        try:
            strategy = str(
                await asyncio.wait_for(page.evaluate(js), timeout=2.0)
                or ""
            ).strip()
        except Exception:
            strategy = ""
        if not strategy:
            continue
        logger.info("[PortalMenu] kicked inbox runtime via %s", strategy)
        try:
            await page.wait_for_load_state("domcontentloaded", timeout=1500)
        except Exception:
            pass
        try:
            await page.wait_for_load_state("load", timeout=1500)
        except Exception:
            pass
        await page.wait_for_timeout(1200)
        return strategy
    try:
        runtime_probe = await asyncio.wait_for(
            page.evaluate(
                """() => ({
                    readyState: document.readyState || "",
                    title: document.title || "",
                    bodyChars: document.body ? String(document.body.innerText || document.body.textContent || "").length : 0,
                    hasShowListVBTK: typeof window.showListVBTK === 'function',
                    hasShowListVanBanByThongKe: typeof window.showListVanBanByThongKe === 'function',
                    hasLink: typeof window.link === 'function',
                    hasJQuery: typeof window.jQuery !== 'undefined' || typeof window.$ !== 'undefined',
                })"""
            ),
            timeout=1.5,
        )
        logger.info("[PortalMenu] inbox runtime unavailable: %s", runtime_probe)
    except Exception as exc:
        logger.info("[PortalMenu] inbox runtime probe failed: %s", exc)
    return ""


async def _open_clean_new_portal_inbox_page(page: Page) -> Page:
    """Open the inbox on a fresh page within the same authenticated browser context."""
    context = page.context
    inbox_url = _build_new_portal_inbox_url(page)
    fresh_page = await context.new_page()
    await _prepare_new_page(fresh_page)
    logger.info("[PortalMenu] open clean inbox page url=%s", inbox_url)
    await fresh_page.goto(inbox_url, wait_until="domcontentloaded", timeout=45000)
    try:
        await fresh_page.wait_for_load_state("load", timeout=12000)
    except Exception:
        pass
    if not await _wait_for_portal_target_ready(
        fresh_page, table_sel="#dt_basic", timeout_s=4.0, poll_s=0.35
    ):
        await _kick_new_portal_inbox_runtime(fresh_page)
    await fresh_page.wait_for_timeout(2500)
    return fresh_page


async def _portal_ready_snapshot(page: Page, table_sel: str = "#dt_basic") -> dict:
    """Collect a compact inbox DOM snapshot without forcing large/slow body reads."""
    if not _browser_alive(page):
        return {}
    try:
        snapshot = await asyncio.wait_for(
            page.evaluate(
                """(tableSelector) => {
                    const compact = (value, limit = 0) => {
                        const text = String(value || "").replace(/\\s+/g, " ").trim();
                        return limit > 0 ? text.slice(0, limit) : text;
                    };
                    const textOf = (node, limit = 0) =>
                        compact(node ? (node.textContent || node.innerText || "") : "", limit);
                    const table = document.querySelector(tableSelector);
                    const wrapper =
                        document.querySelector(tableSelector + '_wrapper')
                        || document.querySelector('.dataTables_wrapper');
                    const info =
                        document.querySelector(tableSelector + '_info')
                        || document.querySelector('.dataTables_info');
                    const containers = [
                        document.querySelector('#content'),
                        document.querySelector('#widget-grid'),
                        document.querySelector('#main'),
                        document.querySelector('article'),
                        document.querySelector('.jarviswidget'),
                    ];
                    const containerText = compact(
                        containers
                            .map((node) => textOf(node, 1200))
                            .filter(Boolean)
                            .join(' '),
                        3500
                    );
                    const bodyText = containerText || textOf(document.body, 2500);
                    const headers = table
                        ? Array.from(table.querySelectorAll('thead th, th'))
                            .slice(0, 12)
                            .map((node) => textOf(node, 120))
                            .filter(Boolean)
                        : [];
                    return {
                        title: compact(document.title || "", 400),
                        href: compact(window.location.href || "", 1000),
                        readyState: compact(document.readyState || "", 40),
                        hasTable: !!table,
                        hasWrapper: !!wrapper,
                        hasInfo: !!info,
                        rowCount: table ? table.querySelectorAll('tbody tr').length : 0,
                        headers,
                        tableText: textOf(table, 3500),
                        infoText: textOf(info, 600),
                        bodyText,
                    };
                }""",
                table_sel,
            ),
            timeout=1.25,
        )
        return snapshot if isinstance(snapshot, dict) else {}
    except Exception:
        return {}


def _portal_snapshot_ready(snapshot: dict) -> bool:
    """Classify a compact DOM snapshot as business-ready inbox content."""
    if not isinstance(snapshot, dict) or not snapshot:
        return False
    title_lower = str(snapshot.get("title", "") or "").lower()
    url_lower = str(snapshot.get("href", "") or "").lower()
    header_text = " ".join(
        str(item or "").strip()
        for item in (snapshot.get("headers") or [])
        if str(item or "").strip()
    ).lower()
    table_lower = str(snapshot.get("tableText", "") or "").lower()
    info_lower = str(snapshot.get("infoText", "") or "").lower()
    body_lower = str(snapshot.get("bodyText", "") or "").lower()
    combined_text = " ".join(part for part in (header_text, table_lower, info_lower, body_lower) if part)
    if not (title_lower or combined_text or url_lower):
        return False

    title_ready = (
        "văn bản đến chờ xử lý" in title_lower
        or "van ban den cho xu ly" in title_lower
    )
    header_groups = (
        ("stt",),
        ("số đến", "so den"),
        ("trích yếu", "trich yeu"),
        ("số ký hiệu", "so ky hieu"),
        ("ngày văn bản", "ngay van ban"),
        ("ngày đến", "ngay den"),
        ("hạn xử lý", "han xu ly"),
        ("đơn vị ban hành", "don vi ban hanh"),
        ("files",),
    )
    header_hits = sum(1 for variants in header_groups if any(text in combined_text for text in variants))
    pager_ready = (
        "tổng số bản ghi" in combined_text
        or "tong so ban ghi" in combined_text
        or ("hiển thị" in combined_text and "bản ghi" in combined_text)
        or ("hien thi" in combined_text and "ban ghi" in combined_text)
    )
    inbox_url_ready = "van_ban_den_ca_nhan" in url_lower
    has_table = bool(snapshot.get("hasTable"))
    has_wrapper = bool(snapshot.get("hasWrapper"))
    has_info = bool(snapshot.get("hasInfo"))
    try:
        row_count = int(snapshot.get("rowCount") or 0)
    except Exception:
        row_count = 0
    ascii_table_ready = ("stt" in combined_text) and ("files" in combined_text)
    ascii_pager_ready = ("dang thuc hien" in combined_text) or ("ban ghi" in combined_text)

    if has_table and row_count > 0 and (
        title_ready or inbox_url_ready or header_hits >= 3 or "files" in combined_text
    ):
        return True
    if has_table and header_hits >= 4:
        return True
    if has_wrapper and has_info and (title_ready or inbox_url_ready):
        return True
    if title_ready and pager_ready and header_hits >= 2:
        return True
    if inbox_url_ready and ascii_table_ready:
        return True
    if inbox_url_ready and ("stt" in body_lower) and ascii_pager_ready:
        return True
    return False


async def _portal_text_ready(page: Page, table_sel: str = "#dt_basic") -> bool:
    """Fallback readiness check based on lightweight DOM/text signals."""
    snapshot = await _portal_ready_snapshot(page, table_sel=table_sel)
    return _portal_snapshot_ready(snapshot)


async def _portal_target_ready(page: Page, table_sel: str = "#dt_basic") -> bool:
    """Detect whether the inbox/DataTable screen is already ready enough to continue."""
    if not _browser_alive(page):
        return False
    selectors = (
        table_sel,
        f"{table_sel}_wrapper",
        f"{table_sel}_info",
        ".dataTables_wrapper",
        ".dataTables_info",
        f"{table_sel} tbody tr",
    )
    try:
        snapshot = await asyncio.wait_for(_portal_ready_snapshot(page, table_sel=table_sel), timeout=1.6)
    except Exception:
        snapshot = {}
    if _portal_snapshot_ready(snapshot):
        return True
    if bool(snapshot.get("hasTable")):
        try:
            row_count = int(snapshot.get("rowCount") or 0)
        except Exception:
            row_count = 0
        header_list = snapshot.get("headers") or []
        if row_count > 0 or len(header_list) >= 3:
            return True
    if bool(snapshot.get("hasWrapper")) and bool(snapshot.get("hasInfo")):
        return True
    try:
        scope = await asyncio.wait_for(_resolve_data_frame(page, table_sel), timeout=2.0)
    except Exception:
        scope = page

    try:
        return bool(
            await asyncio.wait_for(
                scope.evaluate(
                    """(selectorList) => {
                        const q = (sel) => {
                            try { return document.querySelector(sel); } catch (e) { return null; }
                        };
                        return selectorList.some((sel) => !!q(sel));
                    }""",
                    list(selectors),
                ),
                timeout=0.9,
            )
        )
    except Exception:
        return False


async def _scope_has_datatable(scope, table_sel: str = "#dt_basic") -> bool:
    """Quick guard for stale frame/page scopes before row lookup work begins."""
    if scope is None:
        return False
    try:
        return await asyncio.wait_for(_portal_target_ready(scope, table_sel=table_sel), timeout=1.5)
    except Exception:
        return False


async def _wait_for_portal_target_ready(
    page: Page,
    *,
    table_sel: str = "#dt_basic",
    timeout_s: float = 8.0,
    poll_s: float = 0.5,
) -> bool:
    """Wait just long enough for the target DataTable/inbox screen to become usable."""
    deadline = time.monotonic() + max(0.5, float(timeout_s))
    while time.monotonic() < deadline:
        try:
            page = await _get_live_page(page.context, page)
        except Exception:
            pass
        remain = max(0.4, deadline - time.monotonic())
        try:
            ready = await asyncio.wait_for(
                _portal_target_ready(page, table_sel=table_sel),
                timeout=min(3.5, remain + 0.25),
            )
        except asyncio.TimeoutError:
            ready = False
            logger.warning(
                "[PortalReadyWait] probe timeout url=%s table=%s",
                getattr(page, "url", ""),
                table_sel,
            )
        if ready:
            return True
        try:
            await page.wait_for_load_state("domcontentloaded", timeout=1200)
        except Exception:
            pass
        try:
            await page.wait_for_load_state("load", timeout=1200)
        except Exception:
            pass
        await asyncio.sleep(max(0.1, float(poll_s)))
    try:
        return await asyncio.wait_for(
            _portal_target_ready(page, table_sel=table_sel),
            timeout=1.25,
        )
    except asyncio.TimeoutError:
        logger.warning(
            "[PortalReadyWait] final probe timeout url=%s table=%s",
            getattr(page, "url", ""),
            table_sel,
        )
        return False


async def _wait_for_portal_login_ready(
    page: Page,
    *,
    table_sel: str = "#dt_basic",
    timeout_s: float = 8.0,
    poll_s: float = 0.5,
):
    """
    Login is considered ready when either the inbox table is already present
    or the portal shell clearly looks authenticated.
    """
    deadline = time.monotonic() + max(0.5, float(timeout_s))
    while time.monotonic() < deadline:
        try:
            if await asyncio.wait_for(
                _portal_target_ready(page, table_sel=table_sel),
                timeout=1.25,
            ):
                return True, "target_ready"
        except asyncio.TimeoutError:
            logger.warning("[LoginTrace] target_ready probe timeout url=%s", getattr(page, "url", ""))
        except Exception as exc:
            logger.info("[LoginTrace] target_ready probe skipped: %s", exc)

        try:
            if await asyncio.wait_for(_page_looks_logged_in(page), timeout=1.25):
                return True, "logged_in_shell"
        except asyncio.TimeoutError:
            logger.warning("[LoginTrace] logged_in probe timeout url=%s", getattr(page, "url", ""))
        except Exception as exc:
            logger.info("[LoginTrace] logged_in probe skipped: %s", exc)

        try:
            await page.wait_for_load_state("domcontentloaded", timeout=800)
        except Exception:
            pass
        await asyncio.sleep(max(0.1, float(poll_s)))
    return False, "timeout"


async def _capture_login_wait_diagnostics(page: Page, label: str = "login_wait") -> dict:
    """Capture a compact login-state snapshot when the portal looks stuck after login."""
    info = {
        "label": label,
        "url": "",
        "title": "",
        "loginVisible": False,
        "tableReady": False,
        "loggedInShell": False,
        "bodySnippet": "",
        "frameUrls": [],
        "screenshot": "",
        "html": "",
    }
    if not _browser_alive(page):
        info["browserAlive"] = False
        return info

    try:
        info["url"] = str(getattr(page, "url", "") or "")
    except Exception:
        info["url"] = ""
    try:
        info["title"] = await page.title()
    except Exception:
        info["title"] = ""
    try:
        info["tableReady"] = await asyncio.wait_for(_portal_target_ready(page), timeout=1.25)
    except Exception:
        info["tableReady"] = False
    try:
        info["loggedInShell"] = await asyncio.wait_for(_page_looks_logged_in(page), timeout=1.25)
    except Exception:
        info["loggedInShell"] = False
    try:
        snapshot = await page.evaluate(
            """() => {
                const passwordVisible = Array.from(document.querySelectorAll("input[type='password'], input#passWord"))
                    .some((node) => !!(node.offsetParent || node.getClientRects().length));
                const userVisible = Array.from(document.querySelectorAll("input#userName, input[name='userName'], input[name='username'], input[name='user']"))
                    .some((node) => !!(node.offsetParent || node.getClientRects().length));
                const body = document.body ? (document.body.innerText || document.body.textContent || "") : "";
                return {
                    loginVisible: !!(passwordVisible || userVisible),
                    bodySnippet: body.slice(0, 1500),
                    frameUrls: Array.from(window.frames || []).slice(0, 5).map((frame) => {
                        try { return frame.location.href || ""; } catch (e) { return "cross-origin"; }
                    }),
                    readyState: document.readyState || "",
                    runtimeFns: {
                        showListVBTK: typeof window.showListVBTK === 'function',
                        showListVanBanByThongKe: typeof window.showListVanBanByThongKe === 'function',
                        link: typeof window.link === 'function',
                        jQuery: typeof window.jQuery !== 'undefined' || typeof window.$ !== 'undefined',
                    },
                };
            }"""
        )
        if isinstance(snapshot, dict):
            info.update(snapshot)
    except Exception as exc:
        info["snapshotError"] = str(exc)

    try:
        script_dir, _, _ = _layout_dirs()
        diag_dir = os.path.join(script_dir, "logs", "diagnostics")
        os.makedirs(diag_dir, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_label = re.sub(r"[^A-Za-z0-9_.-]+", "_", str(label or "login_wait")).strip("_")
        png_path = os.path.join(diag_dir, f"{stamp}_{safe_label}.png")
        html_path = os.path.join(diag_dir, f"{stamp}_{safe_label}.html")
        try:
            await page.screenshot(path=png_path, full_page=True, timeout=2000)
            info["screenshot"] = png_path
        except Exception as exc:
            logger.warning("[LoginDiag] Could not capture screenshot: %s", exc)
        try:
            html = await page.content()
            with open(html_path, "w", encoding="utf-8") as fh:
                fh.write(html)
            info["html"] = html_path
        except Exception as exc:
            logger.warning("[LoginDiag] Could not capture html: %s", exc)
    except Exception as exc:
        logger.warning("[LoginDiag] diagnostics setup failed: %s", exc)

    logger.warning(
        "[LoginDiag] label=%s url=%s title=%s loginVisible=%s tableReady=%s loggedInShell=%s body=%r screenshot=%s html=%s",
        info.get("label"),
        info.get("url"),
        info.get("title"),
        info.get("loginVisible"),
        info.get("tableReady"),
        info.get("loggedInShell"),
        info.get("bodySnippet"),
        info.get("screenshot"),
        info.get("html"),
    )
    return info


async def _recover_portal_inbox_state(
    page: Page,
    *,
    table_sel: str = "#dt_basic",
):
    """Best-effort reload/reopen of the inbox when DataTable paging gets stuck."""
    last_exc = None
    context = None
    diag_page = page
    current_url = ""
    fallback_url = ""
    try:
        context = page.context
    except Exception:
        context = None
    try:
        current_url = str(getattr(page, "url", "") or "")
    except Exception:
        current_url = ""
    if current_url:
        fallback_url = current_url.split("?", 1)[0].strip()
    raw_current_url_lower = current_url.lower()

    def _sanitize_nav_url(raw_url: str) -> str:
        raw_url = str(raw_url or "").strip()
        if not raw_url:
            return ""
        try:
            parsed_url = urlparse(raw_url)
        except Exception:
            return ""
        scheme = (parsed_url.scheme or "").lower()
        if scheme not in {"http", "https"} or not parsed_url.netloc:
            return ""
        return raw_url

    inbox_url = _build_new_portal_inbox_url(page)
    prefer_direct_inbox = (
        not raw_current_url_lower
        or raw_current_url_lower.startswith("chrome-error://")
        or "chromewebdata" in raw_current_url_lower
        or (
            "qlvbdh/main" in raw_current_url_lower
            and "6yxl=van_ban_den_ca_nhan" not in raw_current_url_lower
        )
    )
    current_url = _sanitize_nav_url(current_url)
    fallback_url = _sanitize_nav_url(fallback_url)

    async def _ensure_live_page(candidate: Page, target_url: str = "") -> Page:
        live_page = candidate
        if context is not None:
            try:
                live_page = await _get_live_page(context, candidate)
            except Exception:
                live_page = candidate
        if _browser_alive(live_page):
            return live_page
        if context is None:
            raise RuntimeError("portal_context_unavailable")
        try:
            browser = context.browser
            if browser is not None and hasattr(browser, "is_connected") and not browser.is_connected():
                raise RuntimeError("portal_browser_disconnected")
        except RuntimeError:
            raise
        except Exception:
            pass
        live_page = await context.new_page()
        await _prepare_new_page(live_page)
        goto_url = str(target_url or current_url or fallback_url or "").strip()
        if goto_url:
            await live_page.goto(goto_url, wait_until="domcontentloaded", timeout=20000)
        return live_page

    if prefer_direct_inbox:
        try:
            page = await _ensure_live_page(page, "")
            diag_page = page
            await page.goto(inbox_url, wait_until="domcontentloaded", timeout=25000)
            if not await _wait_for_portal_target_ready(
                page, table_sel=table_sel, timeout_s=4.0, poll_s=0.35
            ):
                await _kick_new_portal_inbox_runtime(page)
            if await _wait_for_portal_target_ready(
                page, table_sel=table_sel, timeout_s=14.0, poll_s=0.35
            ):
                scope = await _resolve_data_frame(page, table_sel=table_sel)
                logger.info("[PortalRecover] Restored inbox via direct inbox goto.")
                return scope
        except Exception as exc:
            last_exc = exc
            logger.warning("[PortalRecover] direct inbox goto failed: %s", exc)

    try:
        page = await _ensure_live_page(page, current_url or fallback_url)
        diag_page = page
        await page.reload(wait_until="domcontentloaded", timeout=20000)
        if await _wait_for_portal_target_ready(
            page, table_sel=table_sel, timeout_s=8.0, poll_s=0.35
        ):
            scope = await _resolve_data_frame(page, table_sel=table_sel)
            logger.info("[PortalRecover] Restored inbox via page.reload().")
            return scope
    except Exception as exc:
        last_exc = exc
        logger.warning("[PortalRecover] page.reload failed: %s", exc)

    try:
        page = await _ensure_live_page(page, current_url or fallback_url)
        diag_page = page
        goto_candidates = [inbox_url, current_url, fallback_url]
        seen_goto_urls: set[str] = set()
        for goto_url in goto_candidates:
            goto_url = str(goto_url or "").strip()
            if not goto_url or goto_url in seen_goto_urls:
                continue
            seen_goto_urls.add(goto_url)
            await page.goto(goto_url, wait_until="domcontentloaded", timeout=20000)
            if not await _wait_for_portal_target_ready(
                page, table_sel=table_sel, timeout_s=3.0, poll_s=0.35
            ):
                await _kick_new_portal_inbox_runtime(page)
            if await _wait_for_portal_target_ready(
                page, table_sel=table_sel, timeout_s=8.0, poll_s=0.35
            ):
                scope = await _resolve_data_frame(page, table_sel=table_sel)
                logger.info("[PortalRecover] Restored inbox via page.goto(%s).", goto_url)
                return scope
    except Exception as exc:
        last_exc = exc
        logger.warning("[PortalRecover] page.goto recovery failed: %s", exc)

    try:
        page = await _ensure_live_page(page, fallback_url or current_url)
        diag_page = page
        fresh_page = await asyncio.wait_for(_open_clean_new_portal_inbox_page(page), timeout=70.0)
        diag_page = fresh_page
        if await _wait_for_portal_target_ready(
            fresh_page, table_sel=table_sel, timeout_s=20.0, poll_s=0.45
        ):
            scope = await _resolve_data_frame(fresh_page, table_sel=table_sel)
            logger.info("[PortalRecover] Restored inbox via clean page.")
            return scope
    except Exception as exc:
        last_exc = exc
        logger.warning("[PortalRecover] clean page recovery failed: %s", exc)

    try:
        page = await _ensure_live_page(page, fallback_url or current_url)
        diag_page = page
        strategy = await asyncio.wait_for(_fast_open_vb_den_menu(page), timeout=24.0)
        if await _wait_for_portal_target_ready(
            page, table_sel=table_sel, timeout_s=16.0, poll_s=0.4
        ):
            scope = await _resolve_data_frame(page, table_sel=table_sel)
            logger.info("[PortalRecover] Restored inbox via menu strategy=%s.", strategy)
            return scope
    except asyncio.TimeoutError as exc:
        last_exc = exc
        logger.warning("[PortalRecover] menu reopen timed out.")
    except Exception as exc:
        last_exc = exc
        logger.warning("[PortalRecover] menu reopen failed: %s", exc)

    try:
        await _capture_login_wait_diagnostics(diag_page, label="portal_inbox_recovery_failed")
    except Exception as diag_exc:
        logger.warning("[PortalRecover] diagnostics capture failed: %s", diag_exc)

    if last_exc:
        raise RuntimeError(f"portal_inbox_recovery_failed: {last_exc}") from last_exc
    raise RuntimeError("portal_inbox_recovery_failed")


async def _fast_open_vb_den_menu(page: Page) -> str:
    """
    Open the VB-den inbox with the quickest safe strategy.

    Returns a short strategy label so the caller can log what worked.
    """
    if await _portal_target_ready(page):
        return "already_ready"

    direct_inbox_url = _build_new_portal_inbox_url(page)
    try:
        await page.goto(direct_inbox_url, wait_until="domcontentloaded", timeout=45000)
        if await _wait_for_portal_target_ready(page, timeout_s=18.0, poll_s=0.45):
            return "direct_goto_legacy_inbox"
        kick_strategy = await _kick_new_portal_inbox_runtime(page)
        if kick_strategy and await _wait_for_portal_target_ready(page, timeout_s=12.0, poll_s=0.4):
            return f"direct_goto+{kick_strategy}"
    except Exception as exc:
        logger.info("[PortalMenu] direct inbox goto skipped: %s", exc)

    candidate_patterns = [
        r"VÄƒn báº£n Ä‘áº¿n chá» xá»­ lÃ½",
        r"VÄƒn báº£n Ä‘áº¿n",
        r"Äáº¿n chá» xá»­ lÃ½",
    ]
    for pattern in candidate_patterns:
        try:
            menu = (
                page.locator("a, button, span, div")
                .filter(has_text=re.compile(pattern, re.IGNORECASE))
                .first
            )
            if await menu.count() > 0:
                await menu.click(timeout=1800)
                if await _wait_for_portal_target_ready(page, timeout_s=12.0, poll_s=0.4):
                    return f"text:{pattern}"
        except Exception:
            continue

    js_openers = [
        """() => {
            const candidates = Array.from(document.querySelectorAll("a,button,span,div"));
            const hit = candidates.find((node) => {
                const text = String(node.innerText || node.textContent || "").toLowerCase();
                return text.includes("vÄƒn báº£n Ä‘áº¿n chá» xá»­ lÃ½")
                    || text.includes("van ban den cho xu ly")
                    || text.includes("vÄƒn báº£n Ä‘áº¿n");
            });
            if (hit) {
                hit.click();
                return "dom_click";
            }
            return "";
        }""",
    ]
    for js in js_openers:
        try:
            strategy = await page.evaluate(js)
        except Exception:
            strategy = ""
        if strategy and await _wait_for_portal_target_ready(page, timeout_s=12.0, poll_s=0.4):
            return str(strategy)
        if strategy:
            kick_strategy = await _kick_new_portal_inbox_runtime(page)
            if kick_strategy and await _wait_for_portal_target_ready(page, timeout_s=10.0, poll_s=0.4):
                return f"{strategy}+{kick_strategy}"

    return "fallback_needed"


def _browser_alive(page_obj) -> bool:
    """Best-effort guard to stop early when the Playwright page is gone."""
    try:
        if page_obj is None or page_obj.is_closed():
            return False
    except Exception:
        return False
    try:
        context = page_obj.context
        browser = context.browser if context is not None else None
        if browser is not None and hasattr(browser, "is_connected"):
            return bool(browser.is_connected())
    except Exception:
        return True
    return True


def _is_portal_relogin_trigger(error_text: str) -> bool:
    text = _normalize_soft_compare(str(error_text or ""))
    if not text:
        return False
    markers = [
        "network",
        "internet",
        "disconnected",
        "errinternetdisconnected",
        "errnetworkchanged",
        "errconnectionreset",
        "errconnectionclosed",
        "timeout",
        "timedout",
        "target page context or browser has been closed",
        "portalinboxrecoveryfailed",
        "portal did not reach a usable post login state",
        "login form is still visible after submit",
        "wait for load state",
        "reload failed",
        "recover failed",
        "portalinboxrecoveryfailed",
        "chromewebdata",
        "chromeerror",
        "errnetworkiosuspended",
        "networkiosuspended",
        "neterr",
        "socket",
        "dns",
    ]
    return any(marker in text for marker in markers)


def _classify_retry_stage(error_text: str, default_stage: str = "TransientError") -> str:
    return "NetworkDisconnected" if _is_portal_relogin_trigger(error_text) else default_stage


async def _get_live_page(context, preferred_page=None):
    """Return the preferred live page or the newest live page from the context."""
    if _browser_alive(preferred_page):
        return preferred_page

    try:
        pages = list(getattr(context, "pages", []) or [])
    except Exception:
        pages = []

    for page in reversed(pages):
        if _browser_alive(page):
            return page

    return preferred_page


async def _prepare_new_page(new_page) -> None:
    """Attach the noise-blocking route and keep popup tabs non-intrusive."""
    try:
        await new_page.route("**/*", _block_noise)
    except Exception:
        pass
    await _minimize_new_page(new_page, force=True)


async def _process_document(
    actual_page: Page,
    data_frame,
    row: dict,
    download_dir: str,
    download_timeout: float = 300.0,
    target_folder: Optional[str] = None,
    target_base: Optional[str] = None,
    target_page: Optional[int] = None,
    collector: Optional[CollectionBehaviorBot] = None,
    portal_info: Optional[dict] = None,
    prefetched_detail_payload: Optional[dict] = None,
) -> tuple[bool, Optional[str], Optional[str]]:
    """
    Orchestrator Ã¢â‚¬â€ Ã„â€˜iÃ¡Â»Âu phÃ¡Â»â€˜i Section 3Ã¢â€ â€™5 cho 1 document theo tÃ¡ÂºÂ§ng browser.

    LuÃ¡Â»â€œng:
      [TÃ¡ÂºÂ§ng 2] _kill_zombie_popups     Ã¢â€ â€™ dÃ¡Â»Ân DOM, state sÃ¡ÂºÂ¡ch
      [TÃ¡ÂºÂ§ng 2+3] _fuzzy_find_row       Ã¢â€ â€™ tÃƒÂ¬m <tr> Ã„â€˜ÃƒÂºng
      [TÃ¡ÂºÂ§ng 2] dblclick force=True     Ã¢â€ â€™ mÃ¡Â»Å¸ popup chi tiÃ¡ÂºÂ¿t
      [TÃ¡ÂºÂ§ng 2] wait_for_selector       Ã¢â€ â€™ chÃ¡Â»Â popup render (signal-based)
      [TÃ¡ÂºÂ§ng 2+3] scroll vÃ¡Â»Â Ã„â€˜Ã¡Â»â€°nh        Ã¢â€ â€™ nÃƒÂºt tÃ¡ÂºÂ£i khÃƒÂ´ng bÃ¡Â»â€¹ iframe PDF che
      [TÃ¡ÂºÂ§ng 4] _wait_for_download      Ã¢â€ â€™ event-driven, timeout linh hoÃ¡ÂºÂ¡t
      [TÃ¡ÂºÂ§ng 2] cleanup popup + search  Ã¢â€ â€™ state sÃ¡ÂºÂ¡ch cho iteration tiÃ¡ÂºÂ¿p

    Returns: (success, temp_file_path, error_message)
    """
    symbol = row.get("so_ky_hieu_col", "")
    so_den = row.get("so_den", "")
    trich_yeu = row.get("trich_yeu_col", "")
    agency = row.get("don_vi_ban_hanh_col", "")
    trid = row.get("tridrecord", "")
    flyid = row.get("flyid", "")
    raw_row_order = row.get("raw_row_order")
    page_row_index = row.get("page_row_index")
    download_strategy = _portal_download_strategy(portal_info)
    strict_master_lookup_fields = (
        _download_toolbar_fields_for_row(row) if download_strategy == "new_portal" else []
    )

    if not _browser_alive(actual_page):
        return False, None, "Browser/page Ã„â€˜ÃƒÂ£ Ã„â€˜ÃƒÂ³ng trÃ†Â°Ã¡Â»â€ºc khi xÃ¡Â»Â­ lÃƒÂ½."

    await _minimize_new_page(actual_page)

    if collector is not None:
        collector.record_stage(
            "document_start",
            outcome="info",
            detail=f"record={row.get('Record_ID', '')}; symbol={symbol}",
            page=target_page,
            extra={"download_strategy": download_strategy},
        )

    prefound_row_loc = None
    prefound_search_applied = False
    prefound_toolbar_blocked = False
    detail_page = actual_page
    opened_detail_page = None
    popup_scope = data_frame
    search_applied = False
    using_prefetched_detail = False

    async def _rehydrate_data_scope(reason: str):
        nonlocal actual_page, data_frame, prefound_row_loc, prefound_search_applied, prefound_toolbar_blocked
        logger.warning(
            "[PortalRecover] %s | record=%s symbol=%s",
            reason,
            row.get("Record_ID", ""),
            symbol,
        )
        if collector is not None:
            collector.record_stage(
                "portal_recover",
                outcome="info",
                detail=f"{reason}; record={row.get('Record_ID', '')}; symbol={symbol}",
                page=target_page,
            )
        data_frame = await asyncio.wait_for(
            _recover_portal_inbox_state(actual_page, table_sel="#dt_basic"),
            timeout=35.0,
        )
        recovered_page = _scope_owner_page(data_frame)
        if _browser_alive(recovered_page) and recovered_page is not actual_page:
            logger.info(
                "[PortalRecover] switched live page after recovery old=%s new=%s",
                getattr(actual_page, "url", ""),
                getattr(recovered_page, "url", ""),
            )
            actual_page = recovered_page
        try:
            await _clear_search(data_frame)
        except Exception:
            pass
        await _kill_zombie_popups(data_frame)
        await _minimize_new_page(actual_page)
        prefound_row_loc = None
        prefound_search_applied = False
        prefound_toolbar_blocked = False
        if target_page:
            try:
                prefound_row_loc = await _portal_pick_visible_row_by_scrape_hint(
                    data_frame,
                    row,
                    table_sel="#dt_basic",
                    log_prefix="[PortalRecover][VisibleRow]",
                )
                if prefound_row_loc is None:
                    (
                        prefound_row_loc,
                        prefound_search_applied,
                        prefound_toolbar_blocked,
                    ) = await _portal_toolbar_find_row(
                        data_frame,
                        row,
                        table_sel="#dt_basic",
                        collector=collector,
                        toolbar_fields=_download_toolbar_fields_for_row(row),
                    )
            except Exception as exc:
                logger.warning("[PortalRecover] hint lookup after recover failed: %s", exc)
        return data_frame

    async def _close_opened_detail_page() -> None:
        nonlocal opened_detail_page
        if opened_detail_page is not None and _browser_alive(opened_detail_page):
            try:
                await opened_detail_page.close()
            except Exception:
                pass
        opened_detail_page = None

    if isinstance(prefetched_detail_payload, dict):
        candidate_page = prefetched_detail_payload.get("detail_page")
        candidate_scope = prefetched_detail_payload.get("popup_scope") or candidate_page
        if candidate_page is not None and _browser_alive(candidate_page):
            detail_page = candidate_page
            opened_detail_page = candidate_page if candidate_page is not actual_page else None
            popup_scope = candidate_scope
            try:
                stable_ok, stable_msg = await _stabilize_prefetched_detail_tab(
                    popup_scope,
                    detail_page,
                    row=row,
                    allow_match_guard=True,
                )
            except Exception:
                stable_ok, stable_msg = False, "prefetch stabilize exception"
            popup_scope = await _resolve_detail_scope(detail_page)
            prefetched_match, prefetched_msg = await _popup_matches_row(
                popup_scope,
                row,
                actual_page=detail_page,
                download_strategy=download_strategy,
            )
            if stable_ok and prefetched_match:
                using_prefetched_detail = True
                logger.info(
                    "[ParallelPrefetch] reuse tab record=%s symbol=%s source=%s ready=%s",
                    row.get("Record_ID", ""),
                    symbol,
                    prefetched_detail_payload.get("prefetch_source", "prefetch"),
                    stable_msg,
                )
            else:
                logger.warning(
                    "[ParallelPrefetch] prefetched tab not stable/mismatch, fallback live resolve: stable=%s guard=%s",
                    stable_msg,
                    prefetched_msg,
                )
                await _close_opened_detail_page()
                detail_page = actual_page
                popup_scope = data_frame

    if not using_prefetched_detail:
        scope_ready = False
        recover_exc = None
        try:
            scope_ready = await _scope_has_datatable(data_frame, "#dt_basic")
        except Exception:
            scope_ready = False
        if not scope_ready:
            try:
                await _rehydrate_data_scope("datatable scope stale before lookup")
            except Exception as exc:
                recover_exc = exc
                logger.warning("[PortalRecover] pre-lookup recover failed: %s", exc)
            try:
                scope_ready = await _scope_has_datatable(data_frame, "#dt_basic")
            except Exception:
                scope_ready = False
            if not scope_ready:
                scope_page = _scope_owner_page(data_frame)
                actual_url = str(getattr(actual_page, "url", "") or "").strip()
                scope_url = str(getattr(scope_page, "url", "") or "").strip()
                detail_parts = []
                if recover_exc:
                    detail_parts.append(str(recover_exc))
                if actual_url:
                    detail_parts.append(f"actual_url={actual_url}")
                if scope_url and scope_url != actual_url:
                    detail_parts.append(f"scope_url={scope_url}")
                detail = " | ".join(part for part in detail_parts if part) or "stale datatable scope"
                return (
                    False,
                    None,
                    f"portal_inbox_recovery_failed before row lookup: {detail}",
                )

        if target_page:
            # Page index is treated as a weak hint only. In this portal the row order can move,
            # so identity must be resolved by business keys (so_den, so_ky_hieu, agency).
            try:
                prefound_row_loc = await _portal_pick_visible_row_by_scrape_hint(
                    data_frame,
                    row,
                    table_sel="#dt_basic",
                    log_prefix="[DownloadStrategy][VisibleRow]",
                )
                if prefound_row_loc is not None:
                    prefound_search_applied = False
                    prefound_toolbar_blocked = False
                else:
                    try:
                        await _clear_search(data_frame)
                    except Exception:
                        pass
                    (
                        prefound_row_loc,
                        prefound_search_applied,
                        prefound_toolbar_blocked,
                    ) = await _portal_toolbar_find_row(
                        data_frame,
                        row,
                        table_sel="#dt_basic",
                        collector=collector,
                        toolbar_fields=_download_toolbar_fields_for_row(row),
                    )
            except Exception as exc:
                logger.warning("[PortalSearch] hint lookup failed: %s", exc)
            if prefound_row_loc is not None:
                logger.info(
                    "[DownloadStrategy] preferred path hit for page=%s symbol='%s'.",
                    target_page,
                    symbol,
                )
            else:
                logger.info(
                    "[DownloadStrategy] preferred path miss on page=%s; fallback strict master-tab lookup for symbol='%s'.",
                    target_page,
                    symbol,
                )

        if prefound_toolbar_blocked:
            logger.warning(
                "[PortalSearch] strict toolbar lookup blocked for record=%s symbol=%s; continue with guarded fuzzy fallback.",
                row.get("Record_ID", ""),
                symbol,
            )

        if not _browser_alive(actual_page):
            return False, None, "Browser/page Ã„â€˜ÃƒÂ£ Ã„â€˜ÃƒÂ³ng trong lÃƒÂºc chuyÃ¡Â»Æ’n trang."

        await _kill_zombie_popups(data_frame)
        logger.info(
            f"[FuzzyFind] Resolve start symbol='{symbol}' so_den='{so_den}' "
            f"page_scraped={target_page} raw_row_order={raw_row_order} page_row_index={page_row_index}"
        )
        if prefound_row_loc is not None:
            row_loc, search_applied = prefound_row_loc, prefound_search_applied
        else:
            if strict_master_lookup_fields:
                logger.info(
                    "[PortalSearch] strict toolbar miss for record=%s after attempts=%s; running guarded fuzzy fallback.",
                    row.get("Record_ID", ""),
                    " -> ".join(strict_master_lookup_fields),
                )
            row_loc, search_applied = await _fuzzy_find_row_robust(
                data_frame,
                symbol,
                so_den=so_den,
                trich_yeu=trich_yeu,
                agency=agency,
                ngay_den=row.get("ngay_den_col", row.get("ngay_den", "")),
                trid=trid,
                flyid=flyid,
                raw_row_order=raw_row_order,
                page_row_index=page_row_index,
                allow_search_trigger=True,
            )

        if row_loc is None:
            recover_reason = (
                f"row lookup miss after fuzzy resolve; so_den={so_den or ''}; "
                f"agency={agency[:80] if agency else ''}"
            )
            try:
                await _rehydrate_data_scope(recover_reason)
                if prefound_row_loc is not None:
                    row_loc, search_applied = prefound_row_loc, prefound_search_applied
                else:
                    row_loc, search_applied = await _fuzzy_find_row_robust(
                        data_frame,
                        symbol,
                        so_den=so_den,
                        trich_yeu=trich_yeu,
                        agency=agency,
                        ngay_den=row.get("ngay_den_col", row.get("ngay_den", "")),
                        trid=trid,
                        flyid=flyid,
                        raw_row_order=raw_row_order,
                        page_row_index=page_row_index,
                        allow_search_trigger=True,
                    )
            except Exception as exc:
                logger.warning("[PortalRecover] row lookup recover failed: %s", exc)

        if row_loc is None:
            if collector is not None:
                collector.record_stage(
                    "document_lookup",
                    outcome="failure",
                    detail=f"record={row.get('Record_ID', '')}; symbol={symbol}",
                    page=target_page,
                )
            return (
                False,
                None,
                f"KhÃƒÂ´ng tÃƒÂ¬m thÃ¡ÂºÂ¥y dÃƒÂ²ng '{symbol}' sau 3 lÃ¡Â»â€ºp tÃƒÂ¬m kiÃ¡ÂºÂ¿m.",
            )

        try:
            await row_loc.scroll_into_view_if_needed()
        except Exception:
            pass
        await asyncio.sleep(0.3)

        popup_scope = data_frame
        if download_strategy == "new_portal":
            middle_page, middle_err = await _open_new_portal_detail_tab(row_loc, actual_page, row)
            if middle_page and _browser_alive(middle_page):
                detail_page = middle_page
                opened_detail_page = middle_page
                popup_scope = await _resolve_detail_scope(detail_page)
                await _wait_for_detail_or_download_ready(popup_scope, detail_page, timeout_ms=4500)
                middle_match, middle_msg = await _popup_matches_row(
                    popup_scope,
                    row,
                    actual_page=detail_page,
                    download_strategy=download_strategy,
                )
                if middle_match:
                    logger.info("[DetailOpen] new_portal middle-click tab OK: %s", middle_msg)
                else:
                    logger.warning(
                        "[DetailOpen] middle-click tab mismatch, fallback dblclick: %s", middle_msg
                    )
                    await _close_opened_detail_page()
                    detail_page = actual_page
                    popup_scope = data_frame
            else:
                logger.info("[DetailOpen] middle-click unavailable, fallback dblclick: %s", middle_err)

        if detail_page is actual_page:
            detail_open_error = ""
            for detail_open_attempt in range(1, 3):
                try:
                    try:
                        await row_loc.scroll_into_view_if_needed()
                    except Exception:
                        pass
                    await asyncio.sleep(0.2)
                    clicked_inline = False
                    if download_strategy == "new_portal":
                        clicked_inline, inline_msg = await _click_new_portal_detail_inline(
                            row_loc, row
                        )
                        if clicked_inline:
                            logger.info(
                                "[DetailOpen] inline target click OK attempt=%s record=%s symbol=%s mode=%s",
                                detail_open_attempt,
                                row.get("Record_ID", ""),
                                symbol,
                                inline_msg,
                            )
                        else:
                            logger.info(
                                "[DetailOpen] inline target unavailable, fallback dblclick attempt=%s record=%s symbol=%s reason=%s",
                                detail_open_attempt,
                                row.get("Record_ID", ""),
                                symbol,
                                inline_msg,
                            )
                    if not clicked_inline:
                        await row_loc.dblclick(force=True)
                    await _wait_for_detail_or_download_ready(data_frame, actual_page, timeout_ms=6000)
                    popup_scope = await _resolve_detail_scope(data_frame)
                    if download_strategy == "new_portal" and clicked_inline and popup_scope is data_frame:
                        logger.info(
                            "[DetailOpen] inline click stayed on list shell; retry forced dblclick record=%s symbol=%s",
                            row.get("Record_ID", ""),
                            symbol,
                        )
                        await row_loc.dblclick(force=True)
                        await _wait_for_detail_or_download_ready(
                            data_frame,
                            actual_page,
                            timeout_ms=6000,
                        )
                        popup_scope = await _resolve_detail_scope(data_frame)
                    detail_open_error = ""
                    break
                except Exception as exc:
                    detail_open_error = str(exc)
                    logger.warning(
                        "[DetailOpen] dblclick failed attempt=%s/2 record=%s symbol=%s err=%s",
                        detail_open_attempt,
                        row.get("Record_ID", ""),
                        symbol,
                        detail_open_error[:300],
                    )
                    if detail_open_attempt >= 2:
                        break
                    try:
                        await _rehydrate_data_scope(
                            f"detail open retry after dblclick failure; so_den={so_den or ''}; symbol={symbol}"
                        )
                        if strict_master_lookup_fields:
                            row_loc, search_applied, retry_toolbar_blocked = await _portal_toolbar_find_row(
                                data_frame,
                                row,
                                table_sel="#dt_basic",
                                collector=collector,
                                toolbar_fields=strict_master_lookup_fields,
                            )
                            if retry_toolbar_blocked:
                                detail_open_error = (
                                    f"Detail open timeout: strict field lock blocked for record={row.get('Record_ID', '')}"
                                )
                                break
                        else:
                            row_loc, search_applied = await _fuzzy_find_row_robust(
                                data_frame,
                                symbol,
                                so_den=so_den,
                                trich_yeu=trich_yeu,
                                agency=agency,
                                ngay_den=row.get("ngay_den_col", row.get("ngay_den", "")),
                                trid=trid,
                                flyid=flyid,
                                raw_row_order=raw_row_order,
                                page_row_index=page_row_index,
                                allow_search_trigger=(download_strategy != "new_portal"),
                            )
                        if row_loc is None:
                            detail_open_error = (
                                f"Detail open timeout: row vanished after self-heal; symbol={symbol}; so_den={so_den}"
                            )
                            break
                    except Exception as recover_exc:
                        detail_open_error = (
                            f"Detail open timeout: self-heal failed for symbol={symbol}; err={recover_exc}"
                        )
                        logger.warning("[DetailOpen] self-heal after dblclick failure failed: %s", recover_exc)
                        break
            if detail_open_error:
                return False, None, f"Detail open timeout: {detail_open_error}"

    try:
        await popup_scope.evaluate("""
            (el) => {
                let t = el;
                while (t && t !== document.body) {
                    if (t.scrollHeight > t.clientHeight) { t.scrollTop = 0; break; }
                    t = t.parentElement;
                }
                window.scrollTo(0, 0);
                document.documentElement.scrollTop = 0;
                document.body.scrollTop = 0;
            }
        """)
    except Exception:
        pass

    attachment_stats = {"total": 0, "pdf": 0, "word": 0, "other": 0}
    if download_strategy == "new_portal":
        await _activate_new_portal_attachment_area(popup_scope, detail_page)
        try:
            attachment_stats = await _read_new_portal_attachment_stats(popup_scope, detail_page)
        except Exception:
            attachment_stats = {"total": 0, "pdf": 0, "word": 0, "other": 0}

    ready_start = time.monotonic()
    download_ready = await _wait_for_popup_download_ready(
        popup_scope,
        detail_page,
        timeout_ms=2500,
        download_strategy=download_strategy,
    )
    logger.info(
        "[PopupReady] download_control=%s elapsed=%.2fs",
        "yes" if download_ready else "no",
        time.monotonic() - ready_start,
    )

    matched, match_msg = await _popup_matches_row(
        popup_scope,
        row,
        actual_page=detail_page,
        download_strategy=download_strategy,
    )
    if not matched:
        logger.warning(f"[PopupGuard] {match_msg}")
        try:
            if download_strategy == "new_portal":
                await _capture_download_control_snapshot(
                    popup_scope,
                    detail_page,
                    label=f"popup_guard_mismatch_{row.get('Record_ID', '')}",
                    row=row,
                )
        except Exception:
            pass
        if collector is not None:
            collector.record_stage(
                "popup_guard",
                outcome="failure",
                detail=match_msg,
                page=target_page,
            )
        await _close_opened_detail_page()
        return False, None, match_msg
    logger.info(f"[PopupGuard] {match_msg}")
    if collector is not None:
        collector.record_stage(
            "popup_guard",
            outcome="success",
            detail=match_msg,
            page=target_page,
        )
    if download_strategy == "new_portal":
        try:
            portal_action_map = await _read_new_portal_action_fields(popup_scope, detail_page)
        except Exception as exc:
            logger.info("[NewPortalActionMap] skip due to error: %s", exc)
            portal_action_map = {}
        if portal_action_map:
            row["tra_lai_vb_col"] = _clean_cell_text(
                portal_action_map.get("tra_lai_vb_col", row.get("tra_lai_vb_col", ""))
            )
            row["chuyen_xu_ly_col"] = _clean_cell_text(
                portal_action_map.get("chuyen_xu_ly_col", row.get("chuyen_xu_ly_col", ""))
            )
            row["van_ban_tra_loi_col"] = _clean_cell_text(
                portal_action_map.get("van_ban_tra_loi_col", row.get("van_ban_tra_loi_col", ""))
            )
            _merge_row_bot_metadata(row, portal_action_map=portal_action_map)
    attachment_count = await _count_popup_file_candidates(popup_scope, download_strategy)
    if download_strategy == "new_portal" and int(attachment_stats.get("total", 0) or 0) > 0:
        attachment_count = int(attachment_stats.get("total", 0) or 0)
    if (
        download_strategy == "new_portal"
        and int(attachment_stats.get("total", 0) or 0) <= 0
        and int(attachment_count or 0) > 0
    ):
        # Fallback when portal summary badges are missing but file candidates are visible.
        attachment_stats = {
            "total": int(attachment_count),
            "pdf": 0,
            "word": 0,
            "other": int(attachment_count),
        }
    if download_strategy == "new_portal" and not download_ready and attachment_count <= 0:
        await _capture_download_control_snapshot(
            popup_scope,
            detail_page,
            label="new_portal_no_download_control",
            row=row,
        )
    download_mode = "multi" if attachment_count > 1 else "single"
    row["download_mode"] = download_mode
    row["attachment_count"] = attachment_count
    if download_strategy == "new_portal":
        row["attachment_summary"] = _attachment_summary_text(attachment_stats)
        row["tracelog"] = _trace_line(
            "ATTACHMENTS",
            row["attachment_summary"],
            row.get("tracelog", ""),
        )
        _merge_row_bot_metadata(
            row,
            attachment_stats=attachment_stats,
            attachment_summary=row["attachment_summary"],
        )
    logger.info(
        f"[DownloadPlan] symbol='{symbol}' mode={download_mode} "
        f"attachment_count={attachment_count} strategy={download_strategy}"
    )
    if collector is not None:
        collector.record_stage(
            "download_plan",
            outcome="info",
            detail=f"mode={download_mode}; attachments={attachment_count}; strategy={download_strategy}",
            page=target_page,
            count=attachment_count,
            extra={"record_id": row.get("Record_ID", ""), "symbol": symbol},
        )

    if download_strategy == "new_portal" and attachment_count > 0:
        individual_ok, individual_path, individual_err, individual_result = (
            await _download_new_portal_individual_attachments(
                popup_scope=popup_scope,
                actual_page=detail_page,
                download_dir=download_dir,
                download_timeout=download_timeout,
                target_folder=target_folder,
                target_base=target_base,
                collector=collector,
                row=row,
            )
        )
        result_stats = dict(individual_result.get("stats", {}) or {})
        result_candidates = list(individual_result.get("candidates", []) or [])
        result_total = int(result_stats.get("total", 0) or 0)
        if result_total <= 0 and result_candidates:
            result_total = len(result_candidates)
            result_stats = {
                "total": result_total,
                "pdf": sum(1 for item in result_candidates if item.get("kind") == "pdf"),
                "word": sum(1 for item in result_candidates if item.get("kind") == "word"),
                "other": sum(
                    1 for item in result_candidates if item.get("kind") not in {"pdf", "word"}
                ),
            }
        if result_total > 0:
            row["attachment_count"] = result_total
            if download_strategy == "new_portal":
                row["attachment_summary"] = _attachment_summary_text(result_stats)
                _merge_row_bot_metadata(
                    row,
                    attachment_stats=result_stats,
                    attachment_summary=row["attachment_summary"],
                )
        downloaded_paths = [
            os.path.abspath(path) for path in individual_result.get("saved_paths", []) if path
        ]
        failure_count = len(individual_result.get("failures", []))
        if downloaded_paths:
            row["download_mode"] = (
                "individual_multi" if len(downloaded_paths) > 1 else "individual_single"
            )
            row["downloaded_attachment_count"] = len(downloaded_paths)
            _merge_row_bot_metadata(
                row,
                downloaded_attachment_paths=downloaded_paths,
                downloaded_attachment_count=len(downloaded_paths),
                attachment_failures=individual_result.get("failures", []),
            )
            row["tracelog"] = _trace_line(
                "DOWNLOAD",
                f"individual={len(downloaded_paths)}/{max(int(row.get('attachment_count', 0) or 0), len(downloaded_paths))} | fail={failure_count}",
                row.get("tracelog", ""),
            )
            await _kill_zombie_popups(data_frame)
            await _close_opened_detail_page()
            if search_applied:
                await _clear_search(data_frame)
            return True, individual_path, individual_err
        if attachment_count > 1:
            strict_stats = individual_result.get("stats", {}) or {}
            strict_total = int(strict_stats.get("total", 0) or 0)
            strict_candidates = len(individual_result.get("candidates", []) or [])
            if strict_total <= 0 and strict_candidates <= 0:
                await _capture_download_control_snapshot(
                    popup_scope,
                    detail_page,
                    label="new_portal_individual_missing_fallback",
                    row=row,
                )
                row["download_mode"] = "new_portal_main_fallback"
                row["new_portal_individual_missing"] = True
                row["tracelog"] = _trace_line(
                    "DOWNLOAD",
                    "NEW_PORTAL individual list not visible; fallback to main viewer download; zip fallback blocked.",
                    row.get("tracelog", ""),
                )
                logger.warning(
                    "[NewPortalDownload] no strict individual items for symbol='%s'; fallback to main viewer control.",
                    symbol,
                )
            else:
                row["tracelog"] = _trace_line(
                    "DOWNLOAD",
                    "Portal moi co nhieu file; bo auto-zip va dung de tranh tai sai.",
                    row.get("tracelog", ""),
                )
                if collector is not None:
                    collector.record_stage(
                        "download_guard",
                        outcome="failure",
                        detail=individual_err or "new portal multi-attachment download failed",
                        page=target_page,
                        extra={"record_id": row.get("Record_ID", ""), "symbol": symbol},
                    )
                await _kill_zombie_popups(data_frame)
                await _close_opened_detail_page()
                if search_applied:
                    await _clear_search(data_frame)
                return False, None, individual_err

    # [TÃ¡ÂºÂ§ng 4] Download event-driven
    direct_ok, direct_path, direct_err = await _try_direct_popup_download(
        popup_scope=popup_scope,
        actual_page=detail_page,
        download_dir=download_dir,
        target_folder=target_folder,
        target_base=target_base,
        collector=collector,
        row=row,
        strategy="direct_url",
    )
    if direct_ok and direct_path:
        direct_ext = os.path.splitext(direct_path)[1].lower()
        if download_strategy == "new_portal" and direct_ext in {".zip", ".rar", ".7z"}:
            try:
                os.remove(direct_path)
            except Exception:
                pass
            row["tracelog"] = _trace_line(
                "DOWNLOAD",
                "NEW_PORTAL blocked archive direct download to avoid saving wrong zip.",
                row.get("tracelog", ""),
            )
            direct_ok = False
            direct_err = (
                "New portal exposed only archive direct download; blocked to avoid wrong zip."
            )
        else:
            await _kill_zombie_popups(data_frame)
            await _close_opened_detail_page()
            if search_applied:
                await _clear_search(data_frame)
            return True, direct_path, None
    logger.info("[DirectDownload] fallback to UI click: %s", direct_err)

    async def _trigger() -> bool:
        clicked = await _click_download_btn_v2(
            popup_scope,
            detail_page,
            mode="main",
            attachment_count=attachment_count,
            download_strategy=download_strategy,
        )
        if not clicked and download_strategy != "new_portal":
            clicked = await _click_download_btn(popup_scope, detail_page)
            if clicked:
                logger.info("[DownloadBtn] Legacy fallback click succeeded after v2 miss.")
        if not clicked and download_strategy == "new_portal":
            await _capture_download_control_snapshot(
                popup_scope,
                detail_page,
                label="new_portal_click_not_found",
                row=row,
            )
        return clicked

    success, tmp_path, err = await _wait_for_download(
        actual_page=detail_page,
        trigger_fn=_trigger,
        download_dir=download_dir,
        timeout_s=download_timeout,
        target_folder=target_folder,
        target_base=target_base,
        collector=collector,
        row=row,
        strategy="new_portal_main" if download_strategy == "new_portal" else "main",
    )
    main_success_path = tmp_path if success else None

    if (
        not success
        and download_strategy == "new_portal"
        and attachment_count > 1
        and target_folder
        and target_base
    ):
        logger.warning(
            "[NewPortalDownload] main click did not emit a download; bundle fallback disabled to avoid wrong zip for symbol='%s'.",
            symbol,
        )
        row["download_mode"] = "blocked_bundle_fallback"
        err = err or "New portal bundle fallback disabled to avoid wrong zip."

    main_ext = os.path.splitext(main_success_path or "")[1].lower()
    new_portal_main_is_archive = download_strategy == "new_portal" and main_ext in {
        ".zip",
        ".rar",
        ".7z",
    }
    if new_portal_main_is_archive:
        try:
            if main_success_path and os.path.exists(main_success_path):
                os.remove(main_success_path)
        except Exception:
            pass
        row["download_mode"] = "blocked_archive_fallback"
        row["bundle_skipped_reason"] = "new_portal_archive_blocked"
        row["tracelog"] = _trace_line(
            "DOWNLOAD",
            "NEW_PORTAL blocked archive download to avoid saving wrong zip.",
            row.get("tracelog", ""),
        )
        logger.warning(
            "[NewPortalDownload] blocked archive download (%s) for symbol='%s'.",
            os.path.basename(main_success_path or ""),
            symbol,
        )
        success, tmp_path, err = (
            False,
            None,
            "New portal archive download blocked to avoid wrong zip.",
        )
    bundle_fallback_used = (
        download_strategy == "new_portal" and row.get("download_mode") == "bundle_fallback"
    )

    if (
        success
        and tmp_path
        and attachment_count > 1
        and target_folder
        and target_base
        and download_strategy != "new_portal"
        and not new_portal_main_is_archive
        and not bundle_fallback_used
    ):
        bundle_base = f"{target_base}__all"

        async def _trigger_bundle() -> bool:
            return await _click_download_btn_v2(
                popup_scope,
                detail_page,
                mode="bundle",
                attachment_count=attachment_count,
                download_strategy=download_strategy,
            )

        bundle_ok, bundle_tmp_path, bundle_err = await _wait_for_download(
            actual_page=detail_page,
            trigger_fn=_trigger_bundle,
            download_dir=download_dir,
            timeout_s=max(60.0, download_timeout / 2),
            target_folder=target_folder,
            target_base=bundle_base,
            collector=collector,
            row=row,
            strategy="bundle",
        )
        if bundle_ok and bundle_tmp_path:
            row["bundle_download_path"] = bundle_tmp_path
            row["bundle_saved_filename"] = os.path.basename(bundle_tmp_path)
            logger.info(f"[DownloadPlan] Bundle OK: {os.path.basename(bundle_tmp_path)}")
        else:
            logger.warning(f"[DownloadPlan] Bundle failed: {bundle_err}")

    # Cleanup Ã¢â‚¬â€ LUÃƒâ€N chÃ¡ÂºÂ¡y dÃƒÂ¹ thÃƒÂ nh cÃƒÂ´ng hay thÃ¡ÂºÂ¥t bÃ¡ÂºÂ¡i
    await _kill_zombie_popups(data_frame)
    await _close_opened_detail_page()
    if search_applied:
        await _clear_search(data_frame)

    if collector is not None:
        collector.record_stage(
            "document_end",
            outcome="success" if success else "failure",
            detail=err or "",
            page=target_page,
            extra={"record_id": row.get("Record_ID", ""), "symbol": symbol},
        )

    return success, tmp_path, err


# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â
# SECTION 7 Ã¢â‚¬â€ MAIN TASK FUNCTION
# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â


async def run_daily_task_vb() -> tuple[Optional[str], Optional[str]]:
    """
    HÃƒÂ m chÃƒÂ­nh Ã„â€˜iÃ¡Â»Âu phÃ¡Â»â€˜i toÃƒÂ n bÃ¡Â»â„¢ luÃ¡Â»â€œng tÃ¡Â»Â« Ã„â€˜Ã¡ÂºÂ§u Ã„â€˜Ã¡ÂºÂ¿n cuÃ¡Â»â€˜i.
    TrÃ¡ÂºÂ£ vÃ¡Â»Â (excel_path, output_dir) Ã„â€˜Ã¡Â»Æ’ caller mÃ¡Â»Å¸ thÃ†Â° mÃ¡Â»Â¥c kÃ¡ÂºÂ¿t quÃ¡ÂºÂ£.
    TrÃ¡ÂºÂ£ vÃ¡Â»Â (None, None) nÃ¡ÂºÂ¿u cÃƒÂ³ lÃ¡Â»â€”i nghiÃƒÂªm trÃ¡Â»Âng.
    """
    logger.info("[MainTask] Khá»Ÿi Ä‘á»™ng STC Daily Task VB")
    notify_user("Khá»Ÿi Ä‘á»™ng nhiá»‡m vá»¥: Táº£i & PhÃ¢n loáº¡i VÄƒn Báº£n Äáº¿n.", "INFO")
    config = load_config()
    browser_cfg = config.get("browser", {})

    # Browser selection with 10s timeout - default to chromium (show FIRST)
    browser_options = {
        "1": ("chromium", "Chromium (Default)", None),
        "2": (
            "edge",
            "Microsoft Edge",
            r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        ),
        "3": ("firefox", "Mozilla Firefox", r"C:\Program Files\Mozilla Firefox\firefox.exe"),
        "4": ("opera", "Opera", None),
        "5": (
            "coccoc",
            "Cá»‘c Cá»‘c",
            r"C:\Users\VAIAGENT\AppData\Local\CocCoc\Browser\Application\browser.exe",
        ),
        "6": (
            "chrome",
            "Google Chrome",
            r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        ),
    }

    def _ask_browser() -> str:
        options = [
            (
                key,
                desc,
                f"Cháº¡y báº±ng {desc}. Máº·c Ä‘á»‹nh lÃ  Chromium náº¿u khÃ´ng chá»n.",
            )
            for key, (_, desc, _) in browser_options.items()
        ]
        return _ask_scrollable_choice(
            title="Chá»n Browser",
            prompt="Chá»n Browser Ä‘á»ƒ cháº¡y:",
            options=options,
            default_choice="1",
            timeout_s=10,
            window_size="540x420",
        )

    popup_mode = _popup_mode()
    prompt_popup_enabled = popup_mode in {"interactive", "passive"}
    auto_default_prompt_mode = popup_mode == "auto_default"
    browser_override = (
        _cli_arg_value("--browser", "--browser-choice")
        or os.environ.get("STC_BROWSER")
        or os.environ.get("STC_BROWSER_CHOICE")
        or browser_cfg.get("type")
        or browser_cfg.get("browser_type")
    )
    choice = ""
    if browser_override:
        override_norm = _normalize(str(browser_override))
        for key, (kind, desc, _exe) in browser_options.items():
            if override_norm in {_normalize(key), _normalize(kind), _normalize(desc)}:
                choice = key
                logger.info("[Browser] Selected by override: %s", desc)
                break
    if not choice:
        if auto_default_prompt_mode or not prompt_popup_enabled:
            choice = "1"
            logger.info("[Browser] Auto-selected default browser in non-interactive mode.")
        else:
            # Keep Tk popups on the main thread. Running them inside an executor
            # can trigger Tcl_AsyncDelete in detached Playwright sessions.
            choice = _ask_browser()
    choice = choice or "1"
    browser_type, browser_name, default_exe = browser_options.get(
        choice, ("chromium", "Chromium", None)
    )

    notify_user(f"ÄÃ£ chá»n: {browser_name}", "INFO")

    # Ã¢â€â‚¬Ã¢â€â‚¬ Load config Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
    notify_user(f"[Config] Active config: {resolve_config_path()}", "INFO")
    stc_cfg = config.get("stc_portal", {})
    dl_cfg = config.get("download_manager", {})
    default_portal_url = stc_cfg.get("url", "https://qlvb.tphcm.gov.vn")
    runtime_output_root = str(
        os.environ.get("STC_OUTPUT_ROOT_CHOICE", "")
        or getattr(builtins, "stc_output_root_choice", "")
        or ""
    ).strip()

    def _normalize_portal_profiles(cfg: dict) -> list[dict]:
        raw_profiles = (
            cfg.get("portal_profiles")
            or cfg.get("profiles")
            or cfg.get("accounts")
            or cfg.get("urls")
            or []
        )
        if isinstance(raw_profiles, dict):
            raw_profiles = [raw_profiles]
        elif isinstance(raw_profiles, str):
            raw_profiles = [{"name": "Portal 1", "url": raw_profiles}]

        profiles: list[dict] = []
        for idx, profile in enumerate(raw_profiles, 1):
            if not isinstance(profile, dict):
                continue
            name = str(profile.get("name") or profile.get("label") or f"Portal {idx}").strip()
            url = str(
                profile.get("url") or profile.get("portal_url") or default_portal_url
            ).strip()
            username = str(
                profile.get("username")
                or profile.get("user_name")
                or profile.get("user")
                or cfg.get("username", "")
            ).strip()
            password = str(
                profile.get("password") or profile.get("pass") or cfg.get("password", "")
            ).strip()
            profiles.append(
                {
                    "key": str(idx),
                    "name": name or f"Portal {idx}",
                    "url": url or default_portal_url,
                    "username": username,
                    "password": password,
                }
            )

        if not profiles:
            profiles.append(
                {
                    "key": "1",
                    "name": "Portal máº·c Ä‘á»‹nh",
                    "url": default_portal_url,
                    "username": str(cfg.get("username", "")).strip(),
                    "password": str(cfg.get("password", "")).strip(),
                }
            )
        return profiles

    portal_profiles = _normalize_portal_profiles(stc_cfg)
    default_portal_profile = next(
        (profile for profile in portal_profiles if _portal_flow_slug(profile) == "new_portal"),
        portal_profiles[0],
    )
    selected_portal = default_portal_profile
    portal_override = (
        os.environ.get("STC_PORTAL_KEY", "")
        or os.environ.get("STC_PORTAL_NAME", "")
        or stc_cfg.get("default_profile_key", "")
        or stc_cfg.get("default_profile_name", "")
    )
    portal_override_norm = _normalize(str(portal_override or ""))
    if portal_override_norm:
        for profile in portal_profiles:
            if portal_override_norm in {
                _normalize(profile.get("key", "")),
                _normalize(profile.get("name", "")),
            }:
                selected_portal = profile
                logger.info("[Portal] Selected by override: %s", profile.get("name", ""))
                break
    if len(portal_profiles) > 1:

        def _ask_portal() -> dict:
            options = [
                (
                    profile["key"],
                    profile["name"],
                    f"URL: {profile['url']}\nUser: {profile['username'] or '(trá»‘ng)'}",
                )
                for profile in portal_profiles
            ]
            choice = _ask_scrollable_choice(
                title="Chá»n Portal",
                prompt="Chá»n URL portal Ä‘á»ƒ cháº¡y:",
                options=options,
                default_choice=default_portal_profile["key"],
                timeout_s=15,
                window_size="640x460",
            )
            for profile in portal_profiles:
                if profile["key"] == choice:
                    return profile
            return default_portal_profile

        if not portal_override_norm:
            if auto_default_prompt_mode or not prompt_popup_enabled:
                selected_portal = default_portal_profile
                logger.info(
                    "[Portal] Auto-selected default portal in non-interactive mode: %s",
                    selected_portal.get("name", ""),
                )
            else:
                selected_portal = _ask_portal()
    notify_user(
        f"ÄÃ£ chá»n portal: {selected_portal['name']} | {selected_portal['url']}", "INFO"
    )
    portal_flow_slug = _portal_flow_slug(selected_portal)
    portal_flow_label = _portal_flow_label(selected_portal)
    portal_flow_folder = _portal_flow_folder(selected_portal)
    notify_user(f"[PortalFlow] {portal_flow_label} | keep scrape/download isolated.", "INFO")
    if auto_default_prompt_mode or not prompt_popup_enabled:
        date_scope = _date_scope_override_from_cli_or_env()
        if date_scope is None:
            date_rules = _load_runtime_rules().get("date_scope", {})
            anchor_date = _parse_date_value(date_rules.get("anchor_date", "today"), default_today=True)
            allowed_days = _date_scope_allowed_days()
            default_days = _safe_int(date_rules.get("default_window_days", 0), 0)
            default_days = default_days if default_days in allowed_days else 0
            date_scope = _build_date_scope(
                default_days,
                anchor_date.isoformat(),
                source="portal_auto_default",
            )
        logger.info(
            "[DateScope] Auto-selected in non-interactive mode: %s",
            _date_scope_summary(date_scope),
        )
    else:
        date_scope = _ask_date_scope_selection()
    notify_user(f"[DateScope] {_date_scope_summary(date_scope)}", "INFO")
    if auto_default_prompt_mode or not prompt_popup_enabled:
        mode_bundle = _mode_bundle_override_from_cli_or_env() or _resolve_mode_bundle("1")
        logger.info(
            "[RunMode] Auto-selected in non-interactive mode: %s",
            _mode_bundle_label(mode_bundle),
        )
    else:
        mode_bundle = _ask_mode_bundle_selection()
    selected_modes = list(mode_bundle.get("selected_modes", [1]))
    primary_mode = int(mode_bundle.get("primary_mode", 1))
    scrape_export_mode = str(mode_bundle.get("primary_scrape_mode", "continue"))
    mode5_enabled = bool(mode_bundle.get("mode5_enabled", False))
    notify_user(f"[RunMode] {_mode_bundle_label(mode_bundle)}", "INFO")
    if mode5_enabled:
        if auto_default_prompt_mode or not prompt_popup_enabled:
            mode5_date_scope = _mode5_scope_override_from_cli_or_env()
            if mode5_date_scope is None:
                today = datetime.now().date().strftime("%d/%m/%Y")
                mode5_date_scope = _build_mode5_date_scope(
                    today,
                    today,
                    source="mode5_auto_default",
                )
            logger.info(
                "[Mode5] Auto-selected in non-interactive mode: %s..%s",
                mode5_date_scope.get("start_date", ""),
                mode5_date_scope.get("end_date", ""),
            )
        else:
            mode5_date_scope = _ask_mode5_date_scope_selection()
    else:
        mode5_date_scope = None
    if mode5_enabled:
        if _date_scope_enabled(mode5_date_scope):
            notify_user(
                f"[Mode5] Ngay den: {mode5_date_scope.get('start_date')}..{mode5_date_scope.get('end_date')}",
                "INFO",
            )
        else:
            notify_user("[Mode5] Chua co khoang ngay hop le, bo qua mode5.", "WARNING")

    behavior_bot = CollectionBehaviorBot(
        work_dir=os.path.dirname(os.path.abspath(__file__)),
        portal_key=str(selected_portal.get("key", "1")),
        portal_name=str(selected_portal.get("name", "Portal")),
        portal_url=str(selected_portal.get("url", default_portal_url)),
    )
    builtins.behavior_collector = behavior_bot
    browser_cfg = config.get("browser", {})
    if not isinstance(browser_cfg, dict):
        browser_cfg = {}
    headless = browser_cfg.get("headless", False)
    behavior_bot.record_stage(
        "environment",
        outcome="info",
        detail=f"browser={browser_name}; headless={headless}; portal={selected_portal['name']}",
    )
    session_status = "done"
    session_detail = ""
    task_log_handler = None
    excel_path: Optional[str] = None
    task_output_dir: Optional[str] = None
    task_log_path: Optional[str] = None
    checkpoint_file: str = ""
    rewrite_selected = 4 in selected_modes
    rewrite_only = rewrite_selected and not any(mode_id in {1, 3} for mode_id in selected_modes)
    dl_count = 0
    err_count = 0
    skip_count = 0
    mode_export_paths: dict[int, str] = {}

    script_dir, work_dir, parent_dir = _layout_dirs()
    saved_output_root = get_global_output_path(parent_dir)
    download_cfg = config.get("download_manager", {})
    if not isinstance(download_cfg, dict):
        download_cfg = {}
    excel_cfg = config.get("excel_export", {})
    if not isinstance(excel_cfg, dict):
        excel_cfg = {}
    cloud_cfg = config.get("cloud_sync", {})
    if not isinstance(cloud_cfg, dict):
        cloud_cfg = {}
    cloud_excel_delay = _safe_float(cloud_cfg.get("post_excel_save_delay_sec"), 0.0)
    cloud_download_delay = _safe_float(
        cloud_cfg.get("post_download_move_delay_sec"), 0.0
    ) + _safe_float(cloud_cfg.get("post_manifest_write_delay_sec"), 0.0)

    storage_root_base = _resolve_output_root_path(
        runtime_output_root=runtime_output_root,
        saved_output_root=saved_output_root,
        download_cfg=download_cfg,
        excel_cfg=excel_cfg,
        work_dir=work_dir,
    )
    runtime_rules = _load_runtime_rules()
    layout_rules = runtime_rules.get("output_layout", {})
    if not isinstance(layout_rules, dict):
        layout_rules = {}
    layout_tokens = _build_runtime_rule_tokens(portal=selected_portal, now=datetime.now())
    # PORTAL FLOW ISOLATION GUIDE:
    # - Moi portal co branch rieng duoi cung 1 output root chung.
    # - Excel/master-scan, checkpoint resume va download folder LUON di theo branch nay.
    # - Nhờ đó OLD PORTAL va NEW PORTAL co the ton tai dong thoi ma khong nham logic skip/download.
    storage_root = os.path.join(storage_root_base, portal_flow_folder)
    legacy_year_folder = _render_runtime_folder_template(
        layout_rules.get("legacy_year_folder_template", ""),
        layout_tokens,
        max_len=40,
        fallback="",
    )
    download_root_tag = _render_runtime_folder_template(
        layout_rules.get("download_root_folder_template", "VBDEN_{YearYY}"),
        layout_tokens,
        max_len=60,
        fallback=f"VBDEN_{datetime.now().strftime('%y')}",
    )
    excel_log_folder = _render_runtime_folder_template(
        layout_rules.get("excel_log_folder_template", "DS ho so can xu ly"),
        layout_tokens,
        max_len=80,
        fallback="DS ho so can xu ly",
    )
    final_dir = (
        os.path.join(storage_root, legacy_year_folder) if legacy_year_folder else storage_root
    )

    download_dir_raw = download_cfg.get("download_dir")
    if _is_legacy_placeholder_path(download_dir_raw, {"./downloads", ".\\downloads", "downloads"}):
        download_dir_raw = None
    # Playwright needs a downloads_path even when the bot saves directly to
    # the verified VBDEN folder. Keep this temp path out of the user output
    # root so no empty "downloads" folder appears beside VBDEN_YY.
    download_dir_base = _resolve_task_path(
        download_dir_raw,
        work_dir,
        os.path.join(script_dir, ".tmp", "downloads"),
    )
    download_dir = os.path.join(download_dir_base, portal_flow_folder)

    checkpoint_base = _resolve_task_path(
        download_cfg.get("checkpoint_file"),
        script_dir,
        os.path.join(script_dir, "checkpoint.json"),
    )
    checkpoint_file = _portalize_file_path(checkpoint_base, selected_portal)
    stop_request_path = _graceful_stop_request_path(work_dir, checkpoint_file)
    os.environ["STC_STOP_REQUEST_PATH"] = stop_request_path

    excel_dir_raw = (
        download_cfg.get("excel_dir") or excel_cfg.get("excel_dir") or excel_cfg.get("output_dir")
    )
    if _is_legacy_placeholder_path(
        excel_dir_raw,
        {".", "./", ".\\", "./output", ".\\output", "output"},
    ):
        excel_dir_raw = None
    configured_excel_dir = _resolve_task_path(
        excel_dir_raw,
        work_dir,
        storage_root,
    )
    # Excel/log can be grouped in a configurable folder under each portal branch.
    excel_dir = (
        configured_excel_dir if excel_dir_raw else os.path.join(storage_root, excel_log_folder)
    )

    os.makedirs(download_dir, exist_ok=True)
    os.makedirs(final_dir, exist_ok=True)
    os.makedirs(excel_dir, exist_ok=True)

    notify_user(f"[Paths] output_root_base={storage_root_base}", "INFO")
    notify_user(
        f"[Paths] portal_branch={storage_root} | excel_log_folder={excel_log_folder} | download_root={download_root_tag}",
        "INFO",
    )
    notify_user(f"[Paths] temp_downloads={download_dir}", "INFO")
    notify_user(f"[Paths] excel={excel_dir}", "INFO")
    notify_user(f"[Paths] downloads={os.path.join(final_dir, download_root_tag)}", "INFO")
    notify_user(f"[Paths] checkpoint={checkpoint_file}", "INFO")
    if cloud_cfg.get("enabled"):
        notify_user(
            "[CloudSync] enabled for cloud-synced outputs; waits will apply after file writes.",
            "INFO",
        )

    # ChÃ¡Â»â€˜ng download trÃƒÂ¹ng lÃ¡ÂºÂ·p LÃ¡Â»â€ºp A: load tÃ¡Â»Â« checkpoint dÃ†Â°Ã¡Â»â€ºi dÃ¡ÂºÂ¡ng set O(1)
    state = load_checkpoint(checkpoint_file)
    resume_requested = bool(mode_bundle.get("resume_enabled", False))
    if resume_requested:
        restored_mode_bundle = _resume_bundle_from_checkpoint_state(state, mode_bundle)
        selected_modes = list(restored_mode_bundle.get("selected_modes", selected_modes))
        primary_mode = int(restored_mode_bundle.get("primary_mode", primary_mode))
        scrape_export_mode = str(
            restored_mode_bundle.get("primary_scrape_mode", scrape_export_mode)
        )
        mode5_enabled = bool(restored_mode_bundle.get("mode5_enabled", mode5_enabled))
        if mode5_enabled and not _date_scope_enabled(mode5_date_scope):
            restored_mode5_scope = state.get("mode5_date_scope")
            if isinstance(restored_mode5_scope, dict):
                mode5_date_scope = dict(restored_mode5_scope)
        notify_user(
            f"[ResumeMode] Khoi phuc mode truoc do: {_mode_bundle_label(restored_mode_bundle)}.",
            "INFO",
        )
    resume_plan = _checkpoint_resume_plan(state) if resume_requested else {"enabled": False}
    state["portal_flow_slug"] = portal_flow_slug
    state["portal_flow_label"] = portal_flow_label
    state["date_scope"] = _date_scope_metadata(date_scope)
    state["scrape_export_mode"] = scrape_export_mode
    state["selected_modes"] = selected_modes
    state["resume_mode_requested"] = resume_requested
    state["resume_plan"] = dict(resume_plan or {})
    if mode5_enabled and _date_scope_enabled(mode5_date_scope):
        state["mode5_date_scope"] = _date_scope_metadata(mode5_date_scope)
    processed_ids: set = set(state.get("processed_ids", []))
    _clear_graceful_stop_request(stop_request_path)
    if 4 in selected_modes:
        processed_ids = set()
        state["processed_ids"] = []
        notify_user(
            "[RunMode] Mode3 rewrite: bo qua processed_ids trong checkpoint cho lan chay nay.",
            "INFO",
        )
    if processed_ids:
        notify_user(f"Resume: bá» qua {len(processed_ids)} tÃ i liá»‡u Ä‘Ã£ táº£i.", "INFO")
    if resume_requested:
        if resume_plan.get("enabled"):
            notify_user(
                f"[ResumeMode] {resume_plan.get('reason', 'resume checkpoint')} | phase={resume_plan.get('phase', 'unknown')}.",
                "INFO",
            )
        else:
            notify_user(
                f"[ResumeMode] Checkpoint khong du dieu kien resume ({resume_plan.get('reason', 'unknown')}), fallback ve mode tiep tuc thuong.",
                "WARNING",
            )
            resume_requested = False
            state["resume_mode_requested"] = False
            state["resume_plan"] = {"enabled": False, "reason": resume_plan.get("reason", "")}

    # Ã¢â€â‚¬Ã¢â€â‚¬ XÃƒÂ¡c Ã„â€˜Ã¡Â»â€¹nh output dir & Naming Convention (Quy tÃ¡ÂºÂ¯c 1) Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
    task_output_dir = excel_dir
    state["last_saved_dir"] = task_output_dir
    set_global_output_path(parent_dir, storage_root_base)
    save_checkpoint(checkpoint_file, state)
    os.makedirs(task_output_dir, exist_ok=True)

    # Log stays with the Excel file in the configurable scrape-output folder.
    task_log_dir = task_output_dir
    os.makedirs(task_log_dir, exist_ok=True)

    rules_path = _runtime_rules_path()
    _load_runtime_rules()
    notify_user(f"[Rules] Active runtime rules: {rules_path}", "INFO")
    base_excel_name = _build_excel_base_name(portal=selected_portal, now=datetime.now())
    discovered_all_old_files = _discover_excel_files_by_mode(task_output_dir, None)
    deferred_rewrite_cleanup_files: list[str] = []
    if rewrite_selected and not rewrite_only:
        deferred_rewrite_cleanup_files = list(discovered_all_old_files)
    if rewrite_only and discovered_all_old_files and not resume_requested:
        removed_excel = 0
        for old_excel in discovered_all_old_files:
            try:
                os.remove(old_excel)
                removed_excel += 1
            except Exception as exc:
                notify_user(
                    f"[RunMode] Rewrite: khong xoa duoc {os.path.basename(old_excel)} ({exc})",
                    "WARNING",
                )
        notify_user(
            f"[RunMode] Mode3 rewrite: da xoa {removed_excel}/{len(discovered_all_old_files)} file Excel cu.",
            "INFO",
        )
        discovered_all_old_files = _discover_excel_files_by_mode(task_output_dir, None)
    discovered_old_files = _discover_excel_files_by_mode(task_output_dir, primary_mode)
    if not discovered_old_files and (resume_requested or primary_mode in {1, 3}):
        discovered_old_files = _discover_excel_files_by_mode(task_output_dir, None)
    latest_old_excel_path = discovered_old_files[0] if discovered_old_files else ""

    if resume_requested and latest_old_excel_path:
        excel_path = latest_old_excel_path
        excel_filename = os.path.basename(excel_path)
        notify_user(
            f"[RunMode] Resume: khoa vao file Excel cu {excel_filename}.",
            "INFO",
        )
    elif scrape_export_mode == "continue" and latest_old_excel_path:
        if _path_has_mode_suffix(latest_old_excel_path, primary_mode):
            excel_path = latest_old_excel_path
            excel_filename = os.path.basename(excel_path)
            notify_user(
                f"[RunMode] Continue: ghi tiep vao file moi nhat {excel_filename}.",
                "INFO",
            )
        else:
            excel_filename, excel_path = _allocate_mode_excel_name(
                task_output_dir,
                base_excel_name,
                primary_mode,
                prefer_existing=False,
            )
            try:
                shutil.copy2(latest_old_excel_path, excel_path)
                notify_user(
                    f"[RunMode] Continue: migrate file cu -> {excel_filename} (suffix mode1).",
                    "INFO",
                )
            except Exception as exc:
                notify_user(
                    f"[RunMode] Continue: khong copy duoc file cu ({exc}), se tao moi {excel_filename}.",
                    "WARNING",
                )
    else:
        excel_filename, excel_path = _allocate_mode_excel_name(
            task_output_dir,
            base_excel_name,
            primary_mode,
            prefer_existing=False,
        )

    task_log_path = os.path.join(work_dir, "logs", "task_runtime.log")
    task_log_handler = None
    notify_user(f"[Paths] task_log={task_log_path}", "INFO")
    if _should_launch_progress_monitor():
        _launch_progress_monitor_if_needed(work_dir, checkpoint_file, task_log_path)
    else:
        _stop_progress_monitor_now(work_dir, label="startup-disabled")

    global_download_mode = "Tá»± Ä‘á»™ng táº£i (trá»« Ã´ chá»n)"
    notify_user(f"Cháº¿ Ä‘á»™ táº£i file: {global_download_mode}", "INFO")

    # KÃƒÂ­ch hoÃ¡ÂºÂ¡t Telemetry
    profiler = AdaptiveTiming(work_dir)
    portal_strategy = _portal_download_strategy(selected_portal)

    # Load browser config
    browser_cfg = config.get("browser", {})
    headless = browser_cfg.get("headless", False)
    auto_minimize_window = bool(browser_cfg.get("auto_minimize_window", True))
    forced_headless = _env_force_headless()
    if forced_headless is not None:
        headless = forced_headless
        if headless:
            auto_minimize_window = False
    detached_live_monitor = _runtime_detached_live_monitor(default=False)
    if detached_live_monitor and "--detached" in sys.argv:
        if bool(headless):
            logger.info(
                "[Browser] Detached live-monitor requested; override headless=False for visible monitoring."
            )
        headless = False
        auto_minimize_window = False
    elif portal_strategy == "new_portal" and "--detached" in sys.argv:
        if not bool(headless):
            logger.info(
                "[Browser] Force headless for detached NEW PORTAL to avoid focus stealing and background-frame instability."
            )
        headless = True
        auto_minimize_window = False
    setattr(builtins, "stc_browser_headless", bool(headless))
    setattr(builtins, "stc_auto_minimize_browser", auto_minimize_window)
    setattr(
        builtins,
        "stc_detached_live_monitor",
        bool(detached_live_monitor and "--detached" in sys.argv),
    )
    setattr(builtins, "stc_browser_minimized_once", False)
    setattr(builtins, "stc_last_browser_minimize_ts", 0.0)
    setattr(builtins, "stc_browser_passive_guard", None)
    # Use config path if provided, otherwise use default from browser_options
    executable_path = browser_cfg.get("executable_path") or default_exe

    # Launch normally and let CDP minimize the created browser window so the taskbar icon stays restorable.
    launch_args = [
        "--disable-background-timer-throttling",
        "--disable-backgrounding-occluded-windows",
        "--disable-renderer-backgrounding",
        "--disable-ipc-flooding-protection",
        "--disable-popup-blocking",
        "--ignore-certificate-errors",
    ]
    if not headless and auto_minimize_window:
        launch_args.append("--start-minimized")

    # Build launch kwargs
    launch_kwargs = {
        "headless": headless,
        "downloads_path": download_dir,
        "args": launch_args,
    }
    if not headless:
        # In visible mode we need a restorable browser window for user inspection.
        # Playwright may inject --no-startup-window by default on Chromium, which
        # prevents any visible session from appearing on some Windows machines.
        launch_kwargs["ignore_default_args"] = ["--no-startup-window"]

    # Add channel for browsers that need it
    if browser_type.lower() in ("edge", "opera", "firefox", "coccoc"):
        launch_kwargs["channel"] = browser_type.lower()

    # Add executable_path if specified
    if executable_path:
        launch_kwargs["executable_path"] = executable_path

    notify_user(
        f"Khá»Ÿi Ä‘á»™ng browser: {browser_type} (headless={headless}, auto_minimize={auto_minimize_window})",
        "INFO",
    )

    async with async_playwright() as p:
        # Map browser type to Playwright browser launcher
        browser_map = {
            "chrome": p.chromium,
            "chromium": p.chromium,
            "firefox": p.firefox,
            "edge": p.chromium,
            "opera": p.chromium,
            "coccoc": p.chromium,
        }
        browser_launcher = browser_map.get(browser_type.lower(), p.chromium)
        browser = await browser_launcher.launch(**launch_kwargs)
        _start_passive_browser_guard(browser)
        storage_state_path = _browser_state_path(work_dir, selected_portal, browser_type)
        context_kwargs = {
            "accept_downloads": True,
            "ignore_https_errors": True,
        }
        if os.path.exists(storage_state_path):
            context_kwargs["storage_state"] = storage_state_path
            notify_user(f"[Session] DÃ¹ng láº¡i browser session: {storage_state_path}", "INFO")
        try:
            context = await browser.new_context(**context_kwargs)
        except OSError as exc:
            if context_kwargs.get("storage_state") and getattr(exc, "errno", None) == 22:
                quarantined = _quarantine_browser_state_file(storage_state_path)
                logger.warning(
                    "[Session] Invalid browser storage_state; fallback to clean context. source=%s quarantined=%s error=%s",
                    storage_state_path,
                    quarantined,
                    exc,
                )
                notify_user(
                    "[Session] File session browser cu bi loi, bo qua session cu va mo browser moi.",
                    "WARNING",
                )
                context_kwargs.pop("storage_state", None)
                context = await browser.new_context(**context_kwargs)
            else:
                raise
        context.on("page", lambda new_page: asyncio.create_task(_prepare_new_page(new_page)))

        actual_page = await context.new_page()
        if not headless and browser_type.lower() in {"chrome", "chromium", "edge", "opera", "coccoc"}:
            await _close_spurious_startup_pages(actual_page)
        await actual_page.route("**/*", _block_noise)
        await _minimize_new_page(actual_page, force=True)

        try:
            # Ã¢â€â‚¬Ã¢â€â‚¬ [4] LOGIN Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
            state["last_stage"] = "Login"
            save_checkpoint(checkpoint_file, state)
            _raise_if_graceful_stop_requested(
                stop_request_path=stop_request_path,
                state=state,
                checkpoint_file=checkpoint_file,
                phase="Login",
            )
            portal_strategy = _portal_download_strategy(selected_portal)
            login_wait = behavior_bot.recommended_wait("login", profiler.get_wait("login", 5.0))
            if portal_strategy == "new_portal":
                login_wait = min(float(login_wait), 8.0)
            notify_user(
                f"Äang truy cáº­p portal vÃ  Ä‘Äƒng nháº­p... (Adaptive Wait: {login_wait}s)",
                "INFO",
            )

            t0 = time.time()
            login_step = "goto_start"
            state["login_step"] = login_step
            save_checkpoint(checkpoint_file, state)
            logger.info(
                "[LoginTrace] step=%s reuse_session=%s storage_state=%s target=%s",
                login_step,
                os.path.exists(storage_state_path),
                storage_state_path,
                selected_portal.get("url", default_portal_url),
            )
            try:
                await actual_page.goto(
                    selected_portal.get("url", default_portal_url),
                    wait_until="domcontentloaded",
                    timeout=60000,
                )
                login_step = "goto_done"
                state["login_step"] = login_step
                save_checkpoint(checkpoint_file, state)
                logger.info(
                    "[LoginTrace] step=%s url=%s title=%s",
                    login_step,
                    getattr(actual_page, "url", ""),
                    await actual_page.title(),
                )

                username = selected_portal.get("username", stc_cfg.get("username", ""))
                password = selected_portal.get("password", stc_cfg.get("password", ""))
                manual_login_done = False
                login_step = "login_form_precheck"
                state["login_step"] = login_step
                save_checkpoint(checkpoint_file, state)
                if username and password:
                    try:
                        visible_user_fields = await actual_page.locator(
                            "input#userName:visible, input[name='userName' i]:visible, "
                            "input[name='username' i]:visible, input[name='user' i]:visible"
                        ).count()
                        visible_pass_fields = await actual_page.locator(
                            "input#passWord:visible, input[type='password']:visible"
                        ).count()
                        logger.info(
                            "[LoginTrace] step=%s user_fields=%s pass_fields=%s",
                            login_step,
                            visible_user_fields,
                            visible_pass_fields,
                        )
                        if visible_user_fields <= 0 and visible_pass_fields <= 0:
                            manual_login_done = True
                            logger.info(
                                "[Login] No visible login form after goto; using existing session/manual login."
                            )
                            notify_user(
                                "[Session] Khong thay form login visible, tiep tuc bang session hien tai.",
                                "INFO",
                            )
                    except Exception as exc:
                        logger.info("[Login] Login form precheck skipped: %s", exc)

                if not (username and password):
                    login_step = "credential_wait"
                    state["login_step"] = login_step
                    save_checkpoint(checkpoint_file, state)
                    logger.info("[LoginTrace] step=%s waiting for manual/config credentials", login_step)
                    stc_cfg, selected_portal, manual_login_done = await _wait_for_portal_credentials(
                        page=actual_page,
                        selected_portal=selected_portal,
                        stc_cfg=stc_cfg,
                        normalize_profiles=_normalize_portal_profiles,
                        timeout_s=300,
                        poll_s=5,
                    )
                    username = selected_portal.get("username", stc_cfg.get("username", ""))
                    password = selected_portal.get("password", stc_cfg.get("password", ""))

                if manual_login_done:
                    login_step = "manual_login_networkidle"
                    state["login_step"] = login_step
                    save_checkpoint(checkpoint_file, state)
                    try:
                        await actual_page.wait_for_load_state("networkidle", timeout=10000)
                    except Exception:
                        pass
                elif not (username and password):
                    raise RuntimeError(
                        "Missing username/password in config.json; stop before opening menu."
                    )
                else:
                    login_step = "fill_credentials"
                    state["login_step"] = login_step
                    save_checkpoint(checkpoint_file, state)
                    user_locator = actual_page.locator(
                        "input#userName, input[name*='user' i], input[type='text']"
                    ).first
                    pass_locator = actual_page.locator(
                        "input#passWord, input[type='password']"
                    ).first
                    logger.info("[LoginTrace] step=%s fill_user_start", login_step)
                    await user_locator.fill(username)
                    logger.info("[LoginTrace] step=%s fill_user_done", login_step)
                    logger.info("[LoginTrace] step=%s fill_pass_start", login_step)
                    await pass_locator.fill(password)
                    logger.info("[LoginTrace] step=%s fill_pass_done", login_step)
                    await asyncio.sleep(0.5)
                    login_step = "submit_login"
                    state["login_step"] = login_step
                    save_checkpoint(checkpoint_file, state)
                    submit_locator = actual_page.locator(
                        "input#submitBtn, "
                        "button[type='submit'], "
                        "input[type='submit'], "
                        "input[value*='Đăng nhập' i], "
                        "input[value*='Dang nhap' i], "
                        "button:has-text('Đăng nhập'), "
                        "button:has-text('Dang nhap'), "
                        "button:has-text('Login')"
                    ).first
                    logger.info("[LoginTrace] step=%s click_start", login_step)
                    try:
                        await submit_locator.click(timeout=5000)
                        logger.info("[LoginTrace] step=%s click_done mode=direct", login_step)
                    except Exception as click_exc:
                        logger.warning(
                            "[LoginTrace] step=%s direct_click_failed err=%s",
                            login_step,
                            click_exc,
                        )
                        click_ok = await force_click_4_layer(
                            actual_page,
                            submit_locator,
                            selector_text="ÄÄƒng nháº­p",
                        )
                        logger.info(
                            "[LoginTrace] step=%s click_done mode=fallback success=%s",
                            login_step,
                            click_ok,
                        )
                        submit_ok = bool(click_ok)
                        if not submit_ok:
                            enter_ok = False
                            try:
                                await pass_locator.press("Enter")
                                logger.info(
                                    "[LoginTrace] step=%s click_done mode=enter_key",
                                    login_step,
                                )
                                await asyncio.sleep(0.75)
                                try:
                                    enter_ok = await asyncio.wait_for(
                                        _page_looks_logged_in(actual_page), timeout=2.0
                                    )
                                except Exception:
                                    enter_ok = False
                            except Exception as enter_exc:
                                logger.info(
                                    "[LoginTrace] step=%s enter_submit_failed err=%s",
                                    login_step,
                                    enter_exc,
                                )
                            submit_ok = bool(enter_ok)
                        if not submit_ok:
                            js_submit_ok = False
                            try:
                                js_submit_ok = await actual_page.evaluate(
                                    """
                                    () => {
                                        const pass =
                                            document.querySelector("input#passWord") ||
                                            document.querySelector("input[type='password']");
                                        const form = (pass && pass.form) || document.querySelector("form");
                                        if (!form) return false;
                                        try {
                                            if (typeof form.requestSubmit === "function") {
                                                form.requestSubmit();
                                                return true;
                                            }
                                        } catch (e) {}
                                        try {
                                            form.submit();
                                            return true;
                                        } catch (e) {
                                            return false;
                                        }
                                    }
                                    """
                                )
                                logger.info(
                                    "[LoginTrace] step=%s click_done mode=js_submit success=%s",
                                    login_step,
                                    js_submit_ok,
                                )
                                if js_submit_ok:
                                    try:
                                        await actual_page.wait_for_load_state(
                                            "networkidle", timeout=8000
                                        )
                                    except Exception:
                                        pass
                                    try:
                                        submit_ok = await asyncio.wait_for(
                                            _page_looks_logged_in(actual_page), timeout=2.0
                                        )
                                    except Exception:
                                        submit_ok = False
                            except Exception as js_exc:
                                logger.info(
                                    "[LoginTrace] step=%s js_submit_failed err=%s",
                                    login_step,
                                    js_exc,
                                )
                        if not submit_ok:
                            raise RuntimeError(
                                "Login submit click failed after direct+fallback+enter+js_submit path."
                            )
                    try:
                        await actual_page.wait_for_load_state("networkidle", timeout=15000)
                        logger.info("[LoginTrace] step=%s networkidle_done", login_step)
                    except Exception as e:
                        notify_user(
                            f"Bá» qua lá»—i chá» máº¡ng á»Ÿ Form ÄÄƒng Nháº­p: {e}", "WARNING"
                        )

                # Chá» Ä‘á»§ Ä‘iá»u kiá»‡n Ä‘á»ƒ Ä‘i tiáº¿p, khÃ´ng ngá»§ cá»©ng toÃ n bá»™ thá»i gian khuyáº¿n nghá»‹.
                notify_user(f"Chá» portal á»•n Ä‘á»‹nh (Adaptive Wait: {login_wait}s)...", "INFO")
                portal_stable = False
                portal_ready_reason = "unknown"
                login_step = "portal_ready_wait"
                state["login_step"] = login_step
                save_checkpoint(checkpoint_file, state)
                try:
                    portal_stable, portal_ready_reason = await asyncio.wait_for(
                        _wait_for_portal_login_ready(
                            actual_page,
                            table_sel="#dt_basic",
                            timeout_s=max(2.0, min(float(login_wait), 8.0)),
                            poll_s=0.4,
                        ),
                        timeout=max(5.0, min(float(login_wait), 8.0) + 3.0),
                    )
                except asyncio.TimeoutError:
                    portal_stable = False
                    portal_ready_reason = "outer_timeout"
                except Exception as exc:
                    portal_stable = False
                    portal_ready_reason = f"error:{exc}"
                if not portal_stable:
                    actual_page = await _get_live_page(context, actual_page)
                    try:
                        login_diag = await asyncio.wait_for(
                            _capture_login_wait_diagnostics(actual_page, "portal_ready_wait"),
                            timeout=5.0,
                        )
                    except asyncio.TimeoutError:
                        login_diag = {
                            "url": str(getattr(actual_page, "url", "") or ""),
                            "loginVisible": False,
                            "loggedInShell": False,
                        }
                        logger.warning(
                            "[LoginDiag] portal_ready_wait diagnostics timed out; continue to recovery."
                        )
                    state["last_error"] = (
                        f"[LoginTrace] portal_ready_wait timeout reason={portal_ready_reason} "
                        f"url={login_diag.get('url', '')} "
                        f"loginVisible={login_diag.get('loginVisible', False)} "
                        f"loggedInShell={login_diag.get('loggedInShell', False)}"
                    )
                    state["last_error_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    save_checkpoint(checkpoint_file, state)
                    if login_diag.get("loginVisible"):
                        raise RuntimeError(
                            "Login form is still visible after submit/manual wait; credentials/session may be invalid."
                        )
                    login_step = "logged_in_probe"
                    state["login_step"] = login_step
                    save_checkpoint(checkpoint_file, state)
                    try:
                        portal_stable = await _page_looks_logged_in(actual_page)
                    except Exception:
                        portal_stable = False
                    if portal_stable:
                        portal_ready_reason = "logged_in_after_diag"
                if not portal_stable:
                    login_step = "portal_ready_recover"
                    state["login_step"] = login_step
                    save_checkpoint(checkpoint_file, state)
                    try:
                        await asyncio.wait_for(
                            _recover_portal_inbox_state(actual_page, table_sel="#dt_basic"),
                            timeout=12.0,
                        )
                        actual_page = await _get_live_page(context, actual_page)
                        portal_stable = True
                        portal_ready_reason = "recovered_inbox"
                    except asyncio.TimeoutError:
                        logger.warning("[LoginTrace] portal recovery after login timed out.")
                    except Exception as exc:
                        logger.warning("[LoginTrace] portal recovery after login failed: %s", exc)
                if not portal_stable:
                    login_step = "portal_ready_cooldown"
                    state["login_step"] = login_step
                    save_checkpoint(checkpoint_file, state)
                    await asyncio.sleep(min(float(login_wait), 3.0))
                    raise RuntimeError(
                        f"Portal did not reach a usable post-login state (reason={portal_ready_reason})."
                    )
                login_duration = time.time() - t0
                profiler.record("login", login_duration)
                behavior_bot.record_stage(
                    "login",
                    outcome="success",
                    duration=login_duration,
                    detail=f"wait={login_wait}s; reason={portal_ready_reason}",
                    extra={"browser": browser_type, "headless": headless},
                )
                logger.info(
                    "[LoginTrace] step=success portal_stable=%s reason=%s duration=%.3fs url=%s",
                    portal_stable,
                    portal_ready_reason,
                    login_duration,
                    getattr(actual_page, "url", ""),
                )
                if portal_ready_reason != "target_ready":
                    notify_user(
                        f"[Login] Portal shell ready ({portal_ready_reason}); opening menu next.",
                        "INFO",
                    )
                notify_user("ÄÄƒng nháº­p thÃ nh cÃ´ng.", "SUCCESS")
            except Exception as exc:
                current_url = ""
                current_title = ""
                try:
                    current_url = str(getattr(actual_page, "url", "") or "")
                except Exception:
                    current_url = ""
                try:
                    current_title = await actual_page.title()
                except Exception:
                    current_title = ""
                retry_stage = _classify_retry_stage(str(exc), "TransientError")
                state["last_stage"] = retry_stage
                state["login_step"] = login_step
                state["last_error"] = (
                    f"[LoginTrace] step={login_step} failed: {exc} | url={current_url} | title={current_title}"
                )
                state["last_error_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                save_checkpoint(checkpoint_file, state)
                if retry_stage == "NetworkDisconnected":
                    notify_user(
                        "[PortalRetry] Portal load/session gap su co. Bot se tu dang nhap lai va resume tu checkpoint.",
                        "WARNING",
                    )
                logger.exception(
                    "[LoginTrace] failed step=%s url=%s title=%s",
                    login_step,
                    current_url,
                    current_title,
                )
                raise
            actual_page = await _get_live_page(context, actual_page)
            if not _browser_alive(actual_page):
                raise RuntimeError(
                    "Browser/page Ä‘Ã£ Ä‘Ã³ng trÆ°á»›c khi má»Ÿ menu VÄƒn Báº£n Äáº¿n."
                )
            try:
                await actual_page.route("**/*", _block_noise)
            except Exception:
                pass

            # Ã¢â€â‚¬Ã¢â€â‚¬ [5] NAVIGATE Ã„â€˜Ã¡ÂºÂ¿n menu VÃ„Æ’n bÃ¡ÂºÂ£n Ã„â€˜Ã¡ÂºÂ¿n Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
            state["last_stage"] = "Navigate"
            save_checkpoint(checkpoint_file, state)
            _raise_if_graceful_stop_requested(
                stop_request_path=stop_request_path,
                state=state,
                checkpoint_file=checkpoint_file,
                phase="Navigate",
            )
            menu_wait = behavior_bot.recommended_wait(
                "menu_load", profiler.get_wait("menu_load", 10.0)
            )
            if portal_strategy == "new_portal":
                menu_wait = min(float(menu_wait), 8.0)
            notify_user(
                f"Äang má»Ÿ menu VÄƒn báº£n Ä‘áº¿n... (Adaptive Wait: {menu_wait}s)", "INFO"
            )

            t0 = time.time()
            menu_strategy = "legacy_text_click"
            try:
                if portal_strategy == "new_portal":
                    try:
                        menu_strategy = await asyncio.wait_for(
                            _fast_open_vb_den_menu(actual_page),
                            timeout=70.0,
                        )
                    except asyncio.TimeoutError:
                        logger.warning(
                            "[PortalMenu] fast_open_vb_den_menu timeout; switch to clean page fallback."
                        )
                        menu_strategy = "fallback_needed"
                    except Exception as fast_menu_exc:
                        logger.warning("[PortalMenu] fast_open_vb_den_menu failed: %s", fast_menu_exc)
                        menu_strategy = "fallback_needed"
                    if menu_strategy == "fallback_needed":
                        try:
                            actual_page = await asyncio.wait_for(
                                _open_clean_new_portal_inbox_page(actual_page),
                                timeout=70.0,
                            )
                            menu_strategy = "clean_inbox_page"
                        except Exception as clean_page_exc:
                            logger.warning("[PortalMenu] clean inbox page failed: %s", clean_page_exc)
                        if menu_strategy == "fallback_needed":
                            raise RuntimeError("fast menu open did not reach the inbox")
                else:
                    menu = (
                        actual_page.locator("a, span, div")
                        .filter(has_text=re.compile(r"V?n b?n ??n ch? x? l?", re.IGNORECASE))
                        .first
                    )
                    await menu.wait_for(state="attached", timeout=6000)
                    await menu.evaluate("node => node.click()")
            except Exception as e:
                actual_page = await _get_live_page(context, actual_page)
                if not _browser_alive(actual_page):
                    raise RuntimeError(
                        "Browser/page ?? ??ng tr??c khi d?ng JS fallback m? menu."
                    ) from e
                notify_user(f"Click menu th?t b?i ({e}), d?ng JS fallback...", "WARNING")
                try:
                    direct_inbox_url = _build_new_portal_inbox_url(actual_page)
                    await actual_page.goto(
                        direct_inbox_url,
                        wait_until="domcontentloaded",
                        timeout=45000,
                    )
                except asyncio.TimeoutError:
                    logger.warning("[PortalMenu] Direct inbox goto timeout; will try inbox recovery.")
                except Exception as js_exc:
                    logger.warning("[PortalMenu] Direct inbox goto failed: %s", js_exc)
                menu_strategy = "direct_goto_fallback"

            notify_user(f"Ch? STC ?? d? li?u... (Adaptive Wait: {menu_wait}s)", "INFO")
            data_ready = await _wait_for_portal_target_ready(
                actual_page,
                table_sel="#dt_basic",
                timeout_s=max(10.0, min(float(menu_wait) + 10.0, 18.0)),
                poll_s=0.4,
            )
            if not data_ready:
                try:
                    data_frame = await asyncio.wait_for(
                        _recover_portal_inbox_state(actual_page, table_sel="#dt_basic"),
                        timeout=24.0,
                    )
                    actual_page = await _get_live_page(context, actual_page)
                    menu_strategy = f"{menu_strategy}+recover"
                    data_ready = True
                    logger.info("[PortalMenu] Inbox recovered after menu open strategy=%s", menu_strategy)
                except asyncio.TimeoutError:
                    logger.warning("[PortalMenu] Inbox recovery after menu open timed out.")
                    data_ready = False
                except Exception as recover_exc:
                    logger.warning("[PortalMenu] Inbox recovery after menu open failed: %s", recover_exc)
                    data_ready = False
            if not data_ready:
                await asyncio.sleep(min(float(menu_wait), 3.0))
            actual_page = await _get_live_page(context, actual_page)
            if not _browser_alive(actual_page):
                raise RuntimeError("Browser/page Ä‘Ã£ Ä‘Ã³ng sau khi má»Ÿ menu VÄƒn Báº£n Äáº¿n.")
            try:
                await actual_page.route("**/*", _block_noise)
            except Exception:
                pass
            menu_duration = time.time() - t0
            profiler.record("menu_load", menu_duration)
            behavior_bot.record_stage(
                "menu_load",
                outcome="success",
                duration=menu_duration,
                detail=f"wait={menu_wait}s; strategy={menu_strategy}",
                extra={"browser": browser_type, "headless": headless},
            )

            # actual_page KHÃƒâ€NG BAO GIÃ¡Â»Å“ bÃ¡Â»â€¹ overwrite
            if not data_ready:
                raise RuntimeError(
                    "PortalInboxRecoveryFailed: portal inbox not ready after menu open + recovery."
                )
            if "data_frame" not in locals() or data_frame is None:
                data_frame = await _resolve_data_frame(actual_page, "#dt_basic")

            # KÃ¡Â»Â¹ thuÃ¡ÂºÂ­t cÃƒÂ o 1 lÃ¡ÂºÂ§n: Ã„ÂÃ¡ÂºÂ©y DataTable lÃƒÂªn 100 dÃƒÂ²ng Ã„â€˜Ã¡Â»Æ’ giÃ¡ÂºÂ£m lÃ¡Â»â€”i phÃƒÂ¢n trang
            try:
                await data_frame.evaluate("""() => {
                        try {
                            if (typeof $ !== 'undefined' && $.fn && $.fn.dataTable) {
                                $('.dataTable, #dt_basic').DataTable().page.len(100).draw();
                            }
                        } catch(e) {}
                    }""")
                await asyncio.sleep(4)
            except Exception:
                pass
            date_scope_rules = _load_runtime_rules().get("date_scope", {})
            date_scope_sort_result = {"ok": False, "reason": "date_scope_disabled"}
            if _date_scope_enabled(date_scope) and _safe_bool(
                date_scope_rules.get("sort_ngay_den_desc", True), True
            ):
                date_scope_sort_result = await _sort_table_by_ngay_den(data_frame, descending=True)
                if date_scope_sort_result.get("ok"):
                    notify_user(
                        f"[DateScope] Da sort Ngay den DESC bang {date_scope_sort_result.get('method', 'unknown')}.",
                        "INFO",
                    )
                else:
                    notify_user(
                        f"[DateScope] Khong sort duoc Ngay den ({date_scope_sort_result.get('reason', 'unknown')}); van loc tung dong.",
                        "WARNING",
                    )

            # Ã¢â€â‚¬Ã¢â€â‚¬ [6] SCRAPE phÃƒÂ¢n trang Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
            resume_download_only = bool(
                resume_requested
                and isinstance(resume_plan, dict)
                and resume_plan.get("enabled")
                and resume_plan.get("phase") == "download"
            )
            resume_scrape_only = bool(
                resume_requested
                and isinstance(resume_plan, dict)
                and resume_plan.get("enabled")
                and resume_plan.get("phase") == "scrape"
            )
            if not resume_download_only:
                state["last_stage"] = "Scraping"
                save_checkpoint(checkpoint_file, state)
                notify_user("Báº¯t Ä‘áº§u quÃ©t dá»¯ liá»‡u theo trang...", "INFO")

            # Load existing records Ã„â€˜Ã¡Â»Æ’ trÃƒÂ¡nh duplicate (Quy tÃ¡ÂºÂ¯c 2 & 3)
            existing_sigs_all: set = set()
            existing_sigs_downloaded: set = set()
            existing_master_rows: list[dict] = []
            existing_master_by_sig: dict[str, dict] = {}
            existing_master_by_business_key: dict[str, dict] = {}
            existing_master_by_portal_id: dict[str, dict] = {}
            old_excel_path_to_delete = None

            # task_output_dir da duoc tach theo portal branch, nen old_files o day chi thuoc DUNG 1 portal.
            # Vi vay logic scrape/download resume se khong doc nham master Excel cua portal con lai.
            old_files = discovered_old_files
            if old_files and (not rewrite_only or resume_requested):
                master_excel_path = old_files[0]
                if (
                    scrape_export_mode == "new_file"
                    and os.path.abspath(master_excel_path) != os.path.abspath(excel_path)
                ):
                    old_excel_path_to_delete = master_excel_path
                else:
                    old_excel_path_to_delete = None
                try:
                    df_ex = read_excel_sheet_with_header_scan(
                        master_excel_path, sheet_name="Daily_Tasks"
                    )
                    df_ex = df_ex.rename(columns=_EXCEL_HEADER_RENAMES)
                    for _old_name, _new_name in _EXCEL_HEADER_RENAMES.items():
                        if _new_name in df_ex.columns and _old_name not in df_ex.columns:
                            df_ex[_old_name] = df_ex[_new_name]
                    master_total_rows = int(len(df_ex.index))
                    for master_idx, (_, r) in enumerate(df_ex.iterrows(), start=1):
                        if (
                            master_idx == 1
                            or master_idx % 50 == 0
                            or master_idx == master_total_rows
                        ):
                            _raise_if_graceful_stop_requested(
                                stop_request_path=stop_request_path,
                                state=state,
                                checkpoint_file=checkpoint_file,
                                phase="LoadMasterExcel",
                                record_id="",
                                symbol="",
                            )
                            update_status_context(
                                stage="Nap du lieu cu / Load master",
                                current=master_idx,
                                total=max(master_total_rows, 1),
                                summary=(
                                    f"Dang nap file cu {master_idx}/{master_total_rows} | "
                                    "Loading old master rows"
                                ),
                                detail=(
                                    f"Master file: {os.path.basename(master_excel_path)} | "
                                    f"loaded {master_idx}/{master_total_rows}"
                                ),
                                level="INFO",
                                extras={
                                    "last_result": "Loading old master rows",
                                    "last_output": os.path.basename(master_excel_path),
                                },
                            )
                        master_row = _excel_series_to_task_row(r)
                        master_in_scope, master_scope_info = _row_matches_date_scope(
                            master_row, date_scope
                        )
                        if not master_in_scope:
                            continue
                        if _date_scope_enabled(date_scope):
                            master_row["date_scope_status"] = master_scope_info.get("status", "")
                        if master_row.get("Record_ID") or _existing_excel_skip_signature(
                            master_row
                        ):
                            existing_master_rows.append(master_row)
                        master_business_key = _row_business_identity_key(master_row)
                        if master_business_key:
                            existing_master_by_business_key.setdefault(
                                master_business_key, master_row
                            )
                        master_portal_id = _row_portal_identity(master_row)
                        if master_portal_id:
                            existing_master_by_portal_id.setdefault(master_portal_id, master_row)
                        # Quy tÃ¡ÂºÂ¯c 2: GhÃƒÂ©p 4 cÃ¡Â»â„¢t lÃƒÂ m Signature Ã„â€˜Ã¡Â»Æ’ deduplicate
                        sig = "|".join(
                            [
                                str(r.get("SÃ¡Â»â€˜ Ã„â€˜Ã¡ÂºÂ¿n", "")).strip().lower(),
                                str(r.get("SÃ¡Â»â€˜ kÃƒÂ½ hiÃ¡Â»â€¡u", "")).strip().lower(),
                                str(r.get("TrÃƒÂ­ch yÃ¡ÂºÂ¿u", "")).strip().lower(),
                                str(r.get("CÃ†Â¡ quan ban hÃƒÂ nh", "")).strip().lower(),
                            ]
                        )
                        sig = _existing_excel_skip_signature(r) or sig
                        if sig == "|||":
                            sig = ""
                        if sig:
                            existing_sigs_all.add(sig)
                            if master_row.get("Record_ID") or _existing_excel_skip_signature(
                                master_row
                            ):
                                existing_master_by_sig.setdefault(sig, master_row)

                            # Quy tÃ¡ÂºÂ¯c 3: KiÃ¡Â»Æ’m tra Tracelog xem Ã„â€˜ÃƒÂ£ tÃ¡ÂºÂ£i file chÃ†Â°a
                            tracelog = str(r.get("Tracelog", "")).lower()
                            if (
                                "tÃ¡ÂºÂ£i ok" in tracelog
                                or "success" in tracelog
                                or "skip_cache_ok" in tracelog
                                or "skip_master_ok" in tracelog
                            ):
                                existing_sigs_downloaded.add(sig)

                    notify_user(
                        f"Ã„ÂÃƒÂ£ nÃ¡ÂºÂ¡p {len(existing_sigs_all)} record tÃ¡Â»Â« file cÃ…Â© (Trong Ã„â€˜ÃƒÂ³ {len(existing_sigs_downloaded)} Ã„â€˜ÃƒÂ£ tÃ¡ÂºÂ£i xong).",
                        "INFO",
                    )
                    logger.info(
                        "[ResumeMaster] loaded %s master row(s) from %s",
                        len(existing_master_rows),
                        master_excel_path,
                    )

                    # Mode tao file moi: copy file cu sang file moi lam base de giu lai data/formula.
                    if old_excel_path_to_delete and old_excel_path_to_delete != excel_path:
                        shutil.copy2(old_excel_path_to_delete, excel_path)

                except Exception as e:
                    notify_user(f"Lá»—i Ä‘á»c file Excel cÅ©: {e}", "WARNING")
            elif 4 in selected_modes:
                notify_user(
                    "[RunMode] Rewrite: bo qua nap master Excel cu, se tao du lieu moi tu dau.",
                    "INFO",
                )

            resume_download_only = bool(
                resume_requested
                and isinstance(resume_plan, dict)
                and resume_plan.get("enabled")
                and resume_plan.get("phase") == "download"
            )
            resume_scrape_only = bool(
                resume_requested
                and isinstance(resume_plan, dict)
                and resume_plan.get("enabled")
                and resume_plan.get("phase") == "scrape"
            )
            if resume_download_only and not existing_master_rows:
                notify_user(
                    "[ResumeMode] Khong tim thay master Excel/checkpoint de noi tiep download; se quet lai binh thuong.",
                    "WARNING",
                )
                resume_download_only = False
            if resume_download_only:
                logger.info(
                    "[ResumeMode] download-only resume cursor=%s total=%s record=%s",
                    resume_plan.get("download_cursor"),
                    resume_plan.get("download_total"),
                    resume_plan.get("record_id", ""),
                )
                notify_user(
                    f"[ResumeMode] Noi tiep phase download tu cursor {resume_plan.get('download_cursor', 0)}.",
                    "INFO",
                )
            elif resume_scrape_only:
                logger.info(
                    "[ResumeMode] scrape resume start_page=%s last_page=%s",
                    resume_plan.get("scrape_start_page"),
                    resume_plan.get("last_scraped_page"),
                )
                notify_user(
                    f"[ResumeMode] Quet tiep tu trang {resume_plan.get('scrape_start_page', 1)} (backtrack an toan 1 trang).",
                    "INFO",
                )

            checkpoint_last_scraped_page = _safe_int(state.get("last_scraped_page", 0), 0)
            historical_scrape_floor = max(1, checkpoint_last_scraped_page)
            for master_row in existing_master_rows:
                historical_page = _portal_position_snapshot(master_row).get("page_scraped")
                if historical_page:
                    historical_scrape_floor = max(historical_scrape_floor, int(historical_page))
            page_num = (
                max(1, _safe_int(resume_plan.get("scrape_start_page", 1), 1))
                if resume_scrape_only
                else 1
            )
            portal_position_probe = _new_portal_position_probe()
            logger.info(
                "[PortalRescan] start_from_page=%s historical_floor=%s checkpoint_last_page=%s master_rows=%s",
                page_num,
                historical_scrape_floor,
                checkpoint_last_scraped_page,
                len(existing_master_rows),
            )
            if resume_scrape_only:
                notify_user(
                    f"[ResumeMode] Scrape resume from page {page_num}. Historical floor={historical_scrape_floor}.",
                    "INFO",
                )
            else:
                notify_user(
                    f"[PortalRescan] Luon quet lai tu trang 1. Muc quet toi thieu theo lich su: trang {historical_scrape_floor}.",
                    "INFO",
                )

            all_data: list = []
            total_web = "???"
            total_pages_web = "???"
            total_web_int: int | None = None
            total_pages_int: int | None = None
            total_pages_hint = None
            portal_total_source = ""
            raw_row_order = 0
            max_hard_pages = 200  # Hard limit cÃ¡Â»Â±c Ã„â€˜Ã¡ÂºÂ¡i: 200 trang ~ 2000 vÃ„Æ’n bÃ¡ÂºÂ£n/ngÃƒÂ y (BÃ¡ÂºÂ¥t khÃ¡ÂºÂ£ thi, nÃ¡ÂºÂ¿u quÃƒÂ¡ lÃƒÂ  lÃ¡Â»â€”i web)
            requested_page_limit = _runtime_page_limit(0)
            if requested_page_limit > 0:
                notify_user(
                    f"[RunLimit] Production run se dung sau {requested_page_limit} page(s).",
                    "INFO",
                )
            consecutive_no_new = 0
            skipped_records = 0
            date_scope_skipped = 0
            consecutive_date_scope_old_pages = 0
            current_session_sigs: set[str] = set()
            current_portal_surface_signatures: set[str] = set()
            current_portal_surface_portal_ids: set[str] = set()
            current_portal_surface_keys: set[tuple[str, str]] = set()
            portal_surface_terminal_reached = False
            portal_surface_terminal_reason = ""
            scrape_start = time.time()
            max_retry_same_page = 5
            retry_count = 0
            page_size_hint = 10
            if resume_download_only:
                all_data = list(existing_master_rows)
                total_web_int = _safe_int(state.get("total_tasks", 0), None)
                total_pages_int = _safe_int(state.get("portal_total_pages", 0), None)
                if total_web_int is not None and total_web_int > 0:
                    total_web = str(total_web_int)
                if total_pages_int is not None and total_pages_int > 0:
                    total_pages_web = str(total_pages_int)
                    total_pages_hint = total_pages_int

            def _apply_detected_portal_totals(
                detected_total,
                detected_pages,
                *,
                allow_zero: bool = False,
                source: str = "",
            ) -> bool:
                nonlocal total_web, total_pages_web, total_web_int, total_pages_int, total_pages_hint, portal_total_source
                detected_total_int = _safe_int(detected_total, None)
                detected_pages_int = _safe_int(detected_pages, None)
                if detected_pages_int is not None and detected_pages_int <= 0:
                    detected_pages_int = None
                if detected_total_int is None:
                    return False
                if detected_total_int > 0:
                    total_web_int = max(int(total_web_int or 0), detected_total_int)
                    total_web = str(total_web_int)
                    if source:
                        portal_total_source = source
                    if detected_pages_int is not None:
                        total_pages_int = max(int(total_pages_int or 0), detected_pages_int)
                        total_pages_web = str(total_pages_int)
                        total_pages_hint = total_pages_int
                    elif int(page_size_hint or 0) > 0:
                        total_pages_int = max(
                            int(total_pages_int or 0),
                            math.ceil(total_web_int / max(int(page_size_hint or 10), 1)),
                        )
                        total_pages_web = str(total_pages_int)
                        total_pages_hint = total_pages_int
                    return True
                if allow_zero and int(total_web_int or 0) <= 0:
                    total_web_int = 0
                    total_web = "0"
                    if source:
                        portal_total_source = source
                    if detected_pages_int is not None:
                        total_pages_int = detected_pages_int
                        total_pages_web = str(total_pages_int)
                        total_pages_hint = total_pages_int
                    return True
                if int(total_web_int or 0) > 0:
                    logger.info(
                        "[DataTableTotal] ignore inconsistent late total=%s pages=%s because sticky total=%s pages=%s already captured",
                        detected_total_int,
                        detected_pages_int,
                        total_web_int,
                        total_pages_int,
                    )
                return False

            def _empty_page_is_valid_end() -> tuple[bool, str]:
                sticky_total = _safe_int(total_web_int, 0)
                total_scraped_and_skipped = len(all_data) + skipped_records
                if page_num <= 1 or sticky_total <= 0 or total_scraped_and_skipped < sticky_total:
                    return False, ""
                expected_pages = _safe_int(total_pages_int, 0)
                if expected_pages <= 0 and int(page_size_hint or 0) > 0:
                    expected_pages = math.ceil(sticky_total / max(int(page_size_hint or 10), 1))
                if expected_pages > 0 and page_num > expected_pages:
                    return True, (
                        f"page={page_num} vuot trang cuoi du kien={expected_pages}; "
                        f"scraped={total_scraped_and_skipped}/{sticky_total}"
                    )
                if (
                    expected_pages > 0
                    and page_num == expected_pages
                    and total_scraped_and_skipped >= sticky_total
                    and page_size_hint <= 1
                ):
                    return True, (
                        f"page={page_num} trung trang cuoi va scraped du tong={sticky_total}"
                    )
                return False, ""

            while not resume_download_only:
                _raise_if_graceful_stop_requested(
                    stop_request_path=stop_request_path,
                    state=state,
                    checkpoint_file=checkpoint_file,
                    phase="Scraping",
                )
                if page_num > max_hard_pages:
                    msg_limit = f"PhÃ¡t hiá»‡n vÃ²ng láº·p vÃ´ táº­n do Web lá»—i (ÄÃ£ vÆ°á»£t má»©c {max_hard_pages} trang). Tá»± Ä‘á»™ng ngáº¯t!"
                    notify_user(msg_limit, "ERROR")
                    _show_popup("Canh bao treo may | Anti-freeze warning", msg_limit, is_error=True)
                    break

                notify_user(f"Äang quÃ©t trang {page_num}...", "INFO")

                # Ã„Âo latency thÃ¡Â»Â±c (ping tÃ¡Â»Â«ng trang) Ã¢â‚¬â€ tÃ¡Â»Â« IT version
                req_start = time.time()

                # Keep one portal-total snapshot from DataTables so portal/scrape/download share the same denominator.
                try:
                    detected_total, detected_pages, _ = await _read_datatable_totals(
                        data_frame, "#dt_basic"
                    )
                    if detected_total is not None:
                        _apply_detected_portal_totals(
                            detected_total,
                            detected_pages,
                            allow_zero=False,
                            source="datatable",
                        )
                except Exception:
                    pass

                if int(total_web_int or 0) <= 0 or (
                    page_num > 1 and int(total_pages_int or 0) <= 1
                ):
                    try:
                        menu_total, menu_source = await _read_portal_menu_total(data_frame)
                        if menu_total is not None and menu_total > 0:
                            menu_pages = math.ceil(menu_total / max(int(page_size_hint or 10), 1))
                            _apply_detected_portal_totals(
                                menu_total,
                                menu_pages,
                                allow_zero=False,
                                source=f"portal_menu:{menu_source or 'unknown'}",
                            )
                    except Exception:
                        pass

                # LÃ¡ÂºÂ¥y tÃ¡Â»â€¢ng sÃ¡Â»â€˜ record nÃ¡ÂºÂ¿u chÃ†Â°a cÃƒÂ³
                if total_web == "???":
                    try:
                        info_txt = await data_frame.locator(
                            ".dataTables_info, #dt_basic_info"
                        ).first.inner_text(timeout=2000)
                        m = re.search(r"cÃ¡Â»Â§a\s+([\d,.]+)\s+dÃ¡Â»Â¯", info_txt, re.IGNORECASE)
                        if m:
                            total_web = m.group(1).replace(",", "").replace(".", "")
                            try:
                                total_web_int = int(total_web)
                                total_pages_int = math.ceil(total_web_int / max(int(page_size_hint or 10), 1))
                                total_pages_web = str(total_pages_int)
                                total_pages_hint = total_pages_int
                                portal_total_source = portal_total_source or "dom_info"
                            except Exception:
                                pass
                    except Exception:
                        pass

                try:
                    page_data = await extract_data_from_table(
                        data_frame,
                        "#dt_basic",
                        collector=behavior_bot,
                        page_number=page_num,
                        total_pages=total_pages_hint,
                    )
                    latency = time.time() - req_start
                    _runtime_note_web_latency(latency)
                    if int(total_web_int or 0) <= 0 or (
                        page_num > 1 and int(total_pages_int or 0) <= 1
                    ):
                        try:
                            detected_total, detected_pages, _ = await _read_datatable_totals(
                                data_frame, "#dt_basic"
                            )
                            _apply_detected_portal_totals(
                                detected_total,
                                detected_pages,
                                allow_zero=(
                                    len(page_data) == 0
                                    and len(all_data) == 0
                                    and skipped_records == 0
                                ),
                                source="datatable_post_extract",
                            )
                        except Exception:
                            pass
                except Exception as exc:
                    latency = time.time() - req_start
                    _runtime_note_web_latency(latency)
                    retry_count += 1
                    state["last_stage"] = "TransientError"
                    state["last_error"] = (
                        f"[ScrapeRecover] page={page_num} extract failed: {exc}"
                    )
                    state["last_error_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    save_checkpoint(checkpoint_file, state)
                    logger.exception(
                        "[ScrapeRecover] extract_data_from_table crashed page=%s retry=%s/%s latency=%.3fs",
                        page_num,
                        retry_count,
                        max_retry_same_page,
                        latency,
                    )
                    try:
                        behavior_bot.record_stage(
                            "scrape_page",
                            outcome="failure",
                            duration=latency,
                            detail=f"exception_retry={retry_count}; error={exc}",
                            page=page_num,
                            count=0,
                            extra={"total_web": total_web, "total_pages": total_pages_web},
                        )
                    except Exception:
                        pass
                    if retry_count >= max_retry_same_page:
                        raise
                    notify_user(
                        f"[ScrapeRecover] Trang {page_num} gap loi doc bang ({exc}). Dang khoi phuc portal va thu lai {retry_count}/{max_retry_same_page}.",
                        "WARNING",
                    )
                    update_widget(
                        f"Trang {page_num} loi doc bang.\nDang khoi phuc portal va thu lai... ({retry_count}/{max_retry_same_page})",
                        stage="Quet du lieu / Scrape",
                        status=f"Trang {page_num} dang thu lai",
                        detail=f"Extract table failed at page {page_num}. Retry {retry_count}/{max_retry_same_page}. Error: {exc}",
                        level="WARNING",
                    )
                    try:
                        data_frame = await _recover_portal_inbox_state(
                            actual_page, table_sel="#dt_basic"
                        )
                    except Exception as recover_exc:
                        logger.warning(
                            "[ScrapeRecover] portal inbox recovery failed page=%s: %s",
                            page_num,
                            recover_exc,
                        )
                    await asyncio.sleep(min(4 + retry_count * 2, 12))
                    continue

                if not page_data:
                    total_scraped_and_skipped = len(all_data) + skipped_records
                    should_stop_empty, empty_reason = _empty_page_is_valid_end()
                    if should_stop_empty:
                        logger.info("[PortalEndScan] stop_on_empty_page %s", empty_reason)
                        notify_user(
                            f"[PortalEndScan] Trang {page_num} khong con du lieu moi. Tong scrape da khop portal ({total_scraped_and_skipped}/{total_web}). Ket thuc quet.",
                            "SUCCESS",
                        )
                        break
                    await _capture_table_diagnostics(
                        actual_page,
                        data_frame,
                        f"empty_page_{page_num}_retry_{retry_count + 1}",
                    )
                    behavior_bot.record_stage(
                        "scrape_page",
                        outcome="failure",
                        duration=latency,
                        detail=f"empty_page_retry={retry_count + 1}",
                        page=page_num,
                        count=0,
                        extra={"total_web": total_web, "total_pages": total_pages_web},
                    )
                    retry_count += 1
                    msg_warn = f"Trang {page_num} khÃƒÂ´ng cÃƒÂ³ dÃ¡Â»Â¯ liÃ¡Â»â€¡u (LÃ¡Â»â€”i web/MÃ¡ÂºÂ¡ng lag). Ã„Âang thÃ¡Â»Â­ lÃ¡ÂºÂ¡i lÃ¡ÂºÂ§n {retry_count}/{max_retry_same_page}..."
                    notify_user(msg_warn, "WARNING")

                    if retry_count >= max_retry_same_page:
                        msg_err = f"QuÃƒÂ¡ {max_retry_same_page} lÃ¡ÂºÂ§n thÃ¡Â»Â­ khÃƒÂ´ng thÃƒÂ nh cÃƒÂ´ng tÃ¡ÂºÂ¡i trang {page_num}. NgÃ¡Â»Â«ng quÃƒÂ©t Ã„â€˜Ã¡Â»Æ’ trÃƒÂ¡nh treo mÃƒÂ¡y."
                        notify_user(msg_err, "ERROR")
                        _show_popup("Loi cao du lieu | Data scrape error", msg_err, is_error=True)
                        break

                    # ChÃ¡Â»Â 10s trÃ†Â°Ã¡Â»â€ºc khi thÃ¡Â»Â­ reload lÃ¡ÂºÂ¡i bÃ¡ÂºÂ£ng (hoÃ¡ÂºÂ·c Ã„â€˜Ã¡Â»Â£i DOM tÃ¡Â»Â± cÃ¡ÂºÂ­p nhÃ¡ÂºÂ­t)
                    update_widget(
                        f"Loi tai trang {page_num}!\nSe thu lai sau 10s... (Lan {retry_count}/{max_retry_same_page})",
                        stage="Quet du lieu / Scrape",
                        status=f"Trang {page_num} dang thu lai",
                        detail=f"Empty page at {page_num}. Retry {retry_count}/{max_retry_same_page} after 10s.",
                        level="WARNING",
                    )
                    await asyncio.sleep(10)
                    continue

                # NÃ¡ÂºÂ¿u lÃ¡ÂºÂ¥y Ã„â€˜Ã†Â°Ã¡Â»Â£c dÃ¡Â»Â¯ liÃ¡Â»â€¡u thÃƒÂ¬ reset bÃ¡Â»â„¢ Ã„â€˜Ã¡ÂºÂ¿m lÃ¡Â»â€”i
                retry_count = 0
                page_size_hint = max(int(page_size_hint or 10), len(page_data))
                global _DATATABLE_PAGE_HINT
                _DATATABLE_PAGE_HINT = page_num

                for page_row_index, r in enumerate(page_data):
                    r["page_row_index"] = page_row_index
                    r["raw_row_order"] = raw_row_order
                    raw_row_order += 1
                    r.update(
                        {
                            "tracelog": _trace_line(
                                "SCRAPE", f"VÃ„Æ’n bÃ¡ÂºÂ£n Ã„â€˜Ã¡ÂºÂ¿n - trang {page_num}"
                            ),
                            "nguoi_thuc_hien": "Bot",
                            "chon_tai_file": "x",
                        }
                    )
                    _sync_excel_row_fields(r)

                page_date_scope_stats = {
                    "in_range": 0,
                    "before_start": 0,
                    "after_end": 0,
                    "unknown_date": 0,
                    "all": 0,
                }
                added = 0
                page_master_existing_matches = 0
                page_current_session_duplicates = 0
                for page_row_index, r in enumerate(page_data):
                    ky_hieu = r.get("so_ky_hieu_col", "")
                    so_den = r.get("so_den", "")
                    trich_yeu = r.get("trich_yeu_col", "")
                    co_quan = r.get("don_vi_ban_hanh_col", "")

                    # BÃ¡Â»â€¢ sung MetaData cho Bot Tracking
                    bot_meta = {
                        "page_scraped": page_num,
                        "page_row_index": page_row_index,
                        "raw_row_order": r.get("raw_row_order", ""),
                        "time_scraped": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "tridrecord": r.get("tridrecord", ""),
                        "flyid": r.get("flyid", ""),
                        "portal_flow_slug": portal_flow_slug,
                        "portal_flow_label": portal_flow_label,
                        "portal_name": str(selected_portal.get("name", "") or ""),
                        "portal_url": str(selected_portal.get("url", "") or ""),
                    }
                    date_in_scope, row_date_scope_info = _row_matches_date_scope(r, date_scope)
                    if _date_scope_enabled(date_scope):
                        status_key = row_date_scope_info.get("status", "unknown_date")
                        page_date_scope_stats[status_key] = (
                            page_date_scope_stats.get(status_key, 0) + 1
                        )
                        bot_meta["date_scope"] = _date_scope_metadata(
                            date_scope, row_date_scope_info
                        )
                        r["date_scope_status"] = status_key
                    r["portal_flow_slug"] = portal_flow_slug
                    r["portal_flow_label"] = portal_flow_label
                    r["Bot_Metadata"] = json.dumps(bot_meta, ensure_ascii=False)
                    if _date_scope_enabled(date_scope):
                        if not date_in_scope:
                            date_scope_skipped += 1
                            skipped_records += 1
                            continue
                        r["tracelog"] = _trace_line(
                            "DATE_SCOPE",
                            _date_scope_trace_message(date_scope, row_date_scope_info),
                            r.get("tracelog", ""),
                        )

                    # Quy tÃ¡ÂºÂ¯c 2: GhÃƒÂ©p 4 cÃ¡Â»â„¢t Ã„â€˜Ã¡Â»Æ’ check trÃƒÂ¹ng
                    sig = "|".join(
                        [
                            so_den.strip().lower(),
                            ky_hieu.strip().lower(),
                            trich_yeu.strip().lower(),
                            co_quan.strip().lower(),
                        ]
                    )
                    biz_key = _row_business_identity_key(r)
                    portal_identity = _row_portal_identity(r)

                    # KiÃ¡Â»Æ’m tra trÃƒÂ¹ng lÃ¡ÂºÂ·p vÃ¡Â»â€ºi file Excel (Quy tÃ¡ÂºÂ¯c 2: NÃ¡ÂºÂ¿u cÃƒÂ³ thÃƒÂ¬ KHÃƒâ€NG add vÃƒÂ o list cÃƒÂ o nÃ¡Â»Â¯a)
                    sig = _existing_excel_skip_signature(r) or sig
                    if (
                        _is_runtime_skip_enabled(
                            "skip_scrape_when_signature_exists_in_master_excel", True
                        )
                        and (
                            sig in existing_sigs_all
                            or (biz_key and biz_key in existing_master_by_business_key)
                            or (portal_identity and portal_identity in existing_master_by_portal_id)
                        )
                    ):
                        master_row = existing_master_by_sig.get(sig)
                        matched_via = "signature"
                        if master_row is None and biz_key:
                            master_row = existing_master_by_business_key.get(biz_key)
                            if master_row is not None:
                                matched_via = "business_key"
                        if master_row is None:
                            master_row = existing_master_by_portal_id.get(portal_identity)
                            if master_row is not None:
                                matched_via = "portal_id_rebind"
                        if master_row is not None:
                            # Let the newest portal scrape refresh business fields for the same
                            # dossier, even if an older workbook version stored a wrong agency.
                            if matched_via == "portal_id_rebind":
                                logger.info(
                                    "[ResumeMaster] portal-id rebind record=%s portal_id=%s old_biz=%s new_biz=%s",
                                    r.get("Record_ID", "") if isinstance(r, dict) else "",
                                    portal_identity,
                                    _row_business_identity_key(master_row),
                                    biz_key,
                                )
                            previous_business_key = _row_business_identity_key(master_row)
                            for key in (
                                "so_den",
                                "hinh_thuc_col",
                                "so_ky_hieu_col",
                                "ngay_van_ban_col",
                                "ngay_den_col",
                                "don_vi_ban_hanh_col",
                                "trich_yeu_col",
                                "han_xu_ly_col",
                                "linh_vuc_col",
                            ):
                                value = r.get(key)
                                if value not in (None, "", []):
                                    master_row[key] = value
                            for key in (
                                "tridrecord",
                                "flyid",
                                "page_scraped",
                                "page_row_index",
                                "raw_row_order",
                                "Bot_Metadata",
                            ):
                                value = r.get(key)
                                if value not in (None, ""):
                                    master_row[key] = value
                            master_row["current_session_signature"] = sig
                            refreshed_business_key = _row_business_identity_key(master_row)
                            if (
                                previous_business_key
                                and previous_business_key != refreshed_business_key
                                and existing_master_by_business_key.get(previous_business_key) is master_row
                            ):
                                existing_master_by_business_key.pop(previous_business_key, None)
                            if biz_key:
                                existing_master_by_business_key[biz_key] = master_row
                            refreshed_portal_id = _row_portal_identity(master_row)
                            if refreshed_portal_id:
                                existing_master_by_portal_id[refreshed_portal_id] = master_row
                            _sync_excel_row_fields(master_row)
                            _update_portal_position_probe(
                                portal_position_probe,
                                signature=sig,
                                current_row=r,
                                reference_row=master_row,
                            )
                            _remember_row_on_portal_surface(
                                master_row,
                                signatures=current_portal_surface_signatures,
                                portal_ids=current_portal_surface_portal_ids,
                                business_keys=current_portal_surface_keys,
                            )
                        else:
                            _remember_row_on_portal_surface(
                                r,
                                signatures=current_portal_surface_signatures,
                                portal_ids=current_portal_surface_portal_ids,
                                business_keys=current_portal_surface_keys,
                            )
                        page_master_existing_matches += 1
                        skipped_records += 1
                        continue
                    if (
                        _is_runtime_skip_enabled(
                            "skip_scrape_when_signature_exists_in_current_session", True
                        )
                        and sig
                        and sig in current_session_sigs
                    ):
                        page_current_session_duplicates += 1
                        continue

                    # KiÃ¡Â»Æ’m tra trÃƒÂ¹ng lÃ¡ÂºÂ·p ngay trong chÃƒÂ­nh session nÃƒÂ y (TrÃ†Â°Ã¡Â»Âng hÃ¡Â»Â£p web lÃ¡ÂºÂ·p data)
                    if _is_runtime_skip_enabled(
                        "skip_scrape_when_same_so_den_and_symbol_exists_in_current_session",
                        True,
                    ) and any(
                        str(x.get("so_den", "")).strip() == so_den.strip()
                        and str(x.get("so_ky_hieu_col", "")).strip() == ky_hieu.strip()
                        for x in all_data
                        if ky_hieu
                    ):
                        page_current_session_duplicates += 1
                        continue

                    # NÃ¡ÂºÂ¿u qua hÃ¡ÂºÂ¿t bÃ¡Â»â„¢ lÃ¡Â»Âc, thÃƒÂªm vÃƒÂ o danh sÃƒÂ¡ch data mÃ¡Â»â€ºi
                    _sync_excel_row_fields(r)
                    all_data.append(r)
                    _remember_row_on_portal_surface(
                        r,
                        signatures=current_portal_surface_signatures,
                        portal_ids=current_portal_surface_portal_ids,
                        business_keys=current_portal_surface_keys,
                    )
                    if sig:
                        current_session_sigs.add(sig)
                    added += 1

                behavior_bot.record_stage(
                    "scrape_page",
                    outcome="success",
                    duration=latency,
                    detail=(
                        f"rows={len(page_data)}; added={added}; "
                        f"matched_master={page_master_existing_matches}; "
                        f"session_duplicates={page_current_session_duplicates}; "
                        f"skipped={skipped_records}"
                    ),
                    page=page_num,
                    count=len(page_data),
                    extra={
                        "total_web": total_web,
                        "total_pages": total_pages_web,
                        "latency": round(latency, 3),
                        "date_scope": _date_scope_metadata(date_scope),
                        "date_scope_page_stats": page_date_scope_stats,
                        "page_master_existing_matches": page_master_existing_matches,
                        "page_current_session_duplicates": page_current_session_duplicates,
                    },
                )

                # Widget vÃ¡Â»â€ºi Ã„â€˜Ã¡ÂºÂ§y Ã„â€˜Ã¡Â»Â§ thÃƒÂ´ng tin: trang/tÃ¡Â»â€¢ng, ETA, ping Ã¢â‚¬â€ tÃ¡Â»Â« IT version
                elapsed = int(time.time() - scrape_start)
                m_el, s_el = divmod(elapsed, 60)
                eta_str = "--:--"
                if total_web != "???" and len(all_data) > 0:
                    try:
                        total_n = int(total_web)
                        curr_n = len(all_data) + skipped_records
                        avg_per_item = elapsed / curr_n if curr_n > 0 else 0
                        remaining = max(0, total_n - curr_n)
                        m_eta, s_eta = divmod(int(remaining * avg_per_item), 60)
                        eta_str = f"{m_eta:02d}:{s_eta:02d}"
                    except Exception:
                        pass

                date_scope_widget_line = (
                    f"\nDateScope skip: {date_scope_skipped} | range: {date_scope.get('start_date')}..{date_scope.get('end_date')}"
                    if _date_scope_enabled(date_scope)
                    else ""
                )
                scrape_current = len(all_data) + skipped_records
                scrape_total_int = int(total_web_int or 0)
                if scrape_total_int <= 0 and total_web != "???":
                    try:
                        scrape_total_int = int(total_web)
                    except Exception:
                        scrape_total_int = 0
                portal_seen_current = (
                    min(scrape_current, scrape_total_int)
                    if scrape_total_int > 0
                    else scrape_current
                )
                portal_page_current = (
                    min(page_num, int(total_pages_int or 0))
                    if int(total_pages_int or 0) > 0
                    else page_num
                )
                portal_page_total_text = (
                    str(total_pages_int)
                    if int(total_pages_int or 0) > 0
                    else (
                        f">={max(page_num, historical_scrape_floor)}"
                        if historical_scrape_floor > 1
                        else "?"
                    )
                )
                scrape_status = (
                    f"Quet du lieu {portal_seen_current}/{scrape_total_int}"
                    if scrape_total_int > 0
                    else f"Quet du lieu trang {portal_page_current}"
                )
                update_widget(
                    f"CÃƒÂ o dÃ¡Â»Â¯ liÃ¡Â»â€¡u: {portal_seen_current}/{total_web} "
                    f"(GiÃ¡Â»Â¯: {len(all_data)}, TrÃƒÂ¹ng/Skip: {skipped_records})\n"
                    f"Trang: {portal_page_current}/{portal_page_total_text} | Time: {m_el:02d}:{s_el:02d} "
                    f"| ETA: {eta_str} | Ping: {latency:.1f}s"
                    f"{date_scope_widget_line}",
                    mode="determinate" if scrape_total_int > 0 else "indeterminate",
                    val=portal_seen_current,
                    maximum=max(scrape_total_int, 1) if scrape_total_int > 0 else 100,
                    stage="Quet du lieu / Scrape",
                    status=scrape_status,
                    detail=(
                        f"Portal total: {total_web} | Current: {portal_seen_current} | Page: {portal_page_current}/{portal_page_total_text} "
                        f"| Keep: {len(all_data)} | Skip: {skipped_records} | ETA: {eta_str} | Ping: {latency:.1f}s"
                        f"{date_scope_widget_line}"
                    ),
                    level="INFO",
                    emit_toast=True,
                    context={
                        "portal_total_text": str(total_web),
                        "portal_current": portal_seen_current,
                        "portal_seen_count": portal_seen_current,
                        "portal_total_source": portal_total_source or "",
                        "page_current": portal_page_current,
                        "page_total_text": str(portal_page_total_text),
                        "keep_count": len(all_data),
                        "skip_count": skipped_records,
                        "eta_text": eta_str,
                        "ping_text": f"{latency:.1f}s",
                        "download_wait_text": "",
                        "download_signal": "",
                    },
                )

                state["last_scraped_page"] = page_num
                state["scraped_rows"] = len(all_data)
                state["scraped_duplicates"] = skipped_records
                if scrape_total_int > 0:
                    state["total_tasks"] = scrape_total_int
                    state["portal_seen_total"] = portal_seen_current
                if int(total_pages_int or 0) > 0:
                    state["portal_total_pages"] = int(total_pages_int)
                state["date_scope_skipped"] = date_scope_skipped
                state["date_scope"] = _date_scope_metadata(date_scope)
                state["portal_position_probe"] = _portal_position_probe_summary(
                    portal_position_probe
                )
                save_checkpoint(checkpoint_file, state)

                if requested_page_limit > 0 and page_num >= requested_page_limit:
                    notify_user(
                        f"[RunLimit] Da hoan tat gioi han {requested_page_limit} page(s). Dung production theo yeu cau.",
                        "SUCCESS",
                    )
                    logger.info("[RunLimit] stop after requested pages=%s", requested_page_limit)
                    break

                page_confirmed_progress = added + page_master_existing_matches
                if (
                    _date_scope_enabled(date_scope)
                    and date_scope_sort_result.get("ok")
                    and _safe_bool(date_scope_rules.get("stop_when_sorted_older", True), True)
                ):
                    parsed_date_rows = (
                        page_date_scope_stats.get("in_range", 0)
                        + page_date_scope_stats.get("before_start", 0)
                        + page_date_scope_stats.get("after_end", 0)
                    )
                    if (
                        parsed_date_rows > 0
                        and page_date_scope_stats.get("before_start", 0) == parsed_date_rows
                        and page_date_scope_stats.get("unknown_date", 0) == 0
                    ):
                        consecutive_date_scope_old_pages += 1
                    else:
                        consecutive_date_scope_old_pages = 0
                    if consecutive_date_scope_old_pages >= 1:
                        notify_user(
                            f"[DateScope] Da gap trang cu hon {date_scope.get('start_date')}; dung quet som.",
                            "SUCCESS",
                        )
                        logger.info(
                            "[DateScope] stop at page=%s stats=%s", page_num, page_date_scope_stats
                        )
                        break

                date_scope_filter_only_page = (
                    _date_scope_enabled(date_scope)
                    and not date_scope_sort_result.get("ok")
                    and page_confirmed_progress == 0
                    and (
                        page_date_scope_stats.get("before_start", 0)
                        + page_date_scope_stats.get("after_end", 0)
                    )
                    > 0
                )
                if page_confirmed_progress == 0 and not date_scope_filter_only_page:
                    consecutive_no_new += 1
                    probe_summary = _portal_position_probe_summary(portal_position_probe)
                    live_total_pages = _safe_int(total_pages_int, 0)
                    adaptive_duplicate_stop_floor = max(
                        historical_scrape_floor,
                        historical_scrape_floor + int(probe_summary.get("extra_pages", 0) or 0),
                    )
                    if live_total_pages > 0:
                        adaptive_duplicate_stop_floor = min(
                            adaptive_duplicate_stop_floor,
                            live_total_pages,
                        )
                    if consecutive_no_new >= 3:
                        if page_num < adaptive_duplicate_stop_floor:
                            logger.info(
                                "[PortalRescan] continue despite no-new streak page=%s streak=%s floor=%s probe=%s",
                                page_num,
                                consecutive_no_new,
                                adaptive_duplicate_stop_floor,
                                probe_summary,
                            )
                            notify_user(
                                f"[PortalRescan] 3 trang dau/chua du do sau lich su (hien tai trang {page_num}/{adaptive_duplicate_stop_floor}). Tiep tuc quet de tranh sot do portal doi vi tri.",
                                "INFO",
                            )
                        else:
                            msg_stop = (
                                "Ã„ÂÃƒÂ£ quÃƒÂ©t 3 trang liÃƒÂªn tiÃ¡ÂºÂ¿p KHÃƒâ€NG CÃƒâ€œ DÃ¡Â»Â® LIÃ¡Â»â€ U MÃ¡Â»Å¡I "
                                f"vÃ  Ä‘Ã£ vÆ°á»£t má»©c quÃ©t an toÃ n theo lá»‹ch sá»­ (trang {adaptive_duplicate_stop_floor}). "
                                "Dá»«ng quÃ©t Ä‘á»ƒ trÃ¡nh láº·p vÃ´ táº­n/lÃ£ng phÃ­ thá»i gian."
                            )
                            notify_user(msg_stop, "WARNING")
                            _show_popup(
                                "Dung som de toi uu tai nguyen | Stop to save resources",
                                msg_stop,
                            )
                            break
                elif date_scope_filter_only_page:
                    consecutive_no_new = 0
                else:
                    consecutive_no_new = 0

                # TÃƒÂ¬m nÃƒÂºt Next phÃƒÂ¢n trang
                next_found = False
                sel = "a:has(i.fa-forward):not(.disabled), a:has(i.fa-chevron-right):not(.disabled), a[title*='TiÃ¡ÂºÂ¿p']:not(.disabled), .paginate_button.next:not(.disabled) a"
                try:
                    btn = data_frame.locator(sel).first
                    if await btn.count() > 0:
                        disabled = await btn.evaluate(
                            "n => n.classList.contains('disabled') || n.style.display === 'none'"
                        )
                        if not disabled:
                            await btn.evaluate("n => n.click()")
                            next_found = True
                except Exception:
                    pass

                if next_found:
                    await asyncio.sleep(3)
                    page_num += 1
                else:
                    # Double check nÃ¡ÂºÂ¿u thÃ¡Â»Â±c sÃ¡Â»Â± hÃ¡ÂºÂ¿t trang hay lÃƒÂ  do nÃƒÂºt Next bÃ¡Â»â€¹ Ã¡ÂºÂ©n do web lag
                    # Define total_scraped_and_skipped BEFORE use
                    total_scraped_and_skipped = len(all_data) + skipped_records
                    live_total_pages = _safe_int(total_pages_int, 0)
                    terminal_partial_page = bool(
                        live_total_pages > 0
                        and page_num >= max(1, live_total_pages - 1)
                        and len(page_data) > 0
                        and len(page_data) < max(int(page_size_hint or 10), 1)
                    )
                    if terminal_partial_page:
                        portal_surface_terminal_reached = True
                        portal_surface_terminal_reason = "terminal_partial_page"
                        logger.info(
                            "[PortalEndScan] stop_on_terminal_partial_page page=%s rows=%s total_pages=%s total_web=%s scraped=%s",
                            page_num,
                            len(page_data),
                            live_total_pages,
                            total_web,
                            total_scraped_and_skipped,
                        )
                        notify_user(
                            f"[PortalEndScan] Trang cuoi chi con {len(page_data)} dong va khong con nut Next. Ket thuc quet tai trang {page_num}/{live_total_pages}.",
                            "SUCCESS",
                        )
                        break
                    try:
                        # PhÃ†Â°Ã†Â¡ng ÃƒÂ¡n 1: Check text hiÃ¡Â»Æ’n thÃ¡Â»â€¹
                        info_txt = await data_frame.locator(
                            ".dataTables_info, #dt_basic_info"
                        ).first.inner_text(timeout=2000)
                        if total_web != "???" and total_scraped_and_skipped < int(total_web):
                            retry_count += 1
                            if retry_count <= max_retry_same_page:
                                msg_wait = f"PhÃƒÂ¡t hiÃ¡Â»â€¡n thiÃ¡ÂºÂ¿u dÃ¡Â»Â¯ liÃ¡Â»â€¡u ({total_scraped_and_skipped}/{total_web}). Ã„Âang thÃ¡Â»Â­ lÃ¡ÂºÂ¡i lÃ¡ÂºÂ§n {retry_count}..."
                                notify_user(msg_wait, "WARNING")
                                await asyncio.sleep(10)
                                continue
                            else:
                                msg_err = f"Ã„ÂÃƒÂ£ thÃ¡Â»Â­ {max_retry_same_page} lÃ¡ÂºÂ§n nhÃ†Â°ng nÃƒÂºt Next vÃ¡ÂºÂ«n bÃ¡Â»â€¹ lÃ¡Â»â€”i Ã¡ÂºÂ©n. DÃ¡Â»Â«ng cÃƒÂ o dÃ¡Â»Â¯ liÃ¡Â»â€¡u sÃ¡Â»â€ºm."
                                notify_user(msg_err, "ERROR")
                                _show_popup("Loi lat trang | Paging error", msg_err, is_error=True)
                                break
                    except Exception:
                        # PhÃ†Â°Ã†Â¡ng ÃƒÂ¡n 2 (DÃƒÂ nh riÃƒÂªng cho hÃ¡Â»â€¡ thÃ¡Â»â€˜ng cÃ…Â© ASP.X): Inject JS Ã„â€˜Ã¡Â»Æ’ kiÃ¡Â»Æ’m tra thuÃ¡Â»â„¢c tÃƒÂ­nh Paging cÃ¡Â»Â§a DataTable nÃ¡Â»â„¢i bÃ¡Â»â„¢
                        try:
                            can_page = await data_frame.evaluate("""() => {
                                    try {
                                        var dt = $('.dataTable, #dt_basic').DataTable();
                                        var info = dt.page.info();
                                        return info.page < info.pages - 1;
                                    } catch(e) { return false; }
                                }""")
                            if can_page:
                                retry_count += 1
                                if retry_count <= max_retry_same_page:
                                    msg_wait = f"JS DataTable API bÃƒÂ¡o cÃƒÂ²n trang nhÃ†Â°ng nÃƒÂºt Next Ã¡ÂºÂ©n/lÃ¡Â»â€”i DOM. Ã„Âang thÃ¡Â»Â­ lÃ¡ÂºÂ¡i lÃ¡ÂºÂ§n {retry_count}..."
                                    notify_user(msg_wait, "WARNING")
                                    await asyncio.sleep(10)
                                    continue
                                else:
                                    break
                        except Exception:
                            pass

                    # Quy tÃ¡ÂºÂ¯c 4: Match sÃ¡Â»â€˜ lÃ†Â°Ã¡Â»Â£ng vÃ¡Â»â€ºi UI web
                    msg_match = f"TÃ¡Â»â€¢ng Data Web: {total_web} | MÃ¡Â»â€ºi cÃƒÂ o: {len(all_data)} | Ã„ÂÃƒÂ£ cÃƒÂ³ Ã¡Â»Å¸ Excel: {skipped_records}"
                    notify_user(msg_match, "INFO")

                    if total_web != "???" and total_scraped_and_skipped != int(total_web):
                        notify_user(
                            f"CÃ¡ÂºÂ£nh bÃƒÂ¡o: DÃ¡Â»Â¯ liÃ¡Â»â€¡u bÃ¡Â»â€¹ lÃ¡Â»â€¡ch (TÃ¡Â»â€¢ng Local: {total_scraped_and_skipped} vs TÃ¡Â»â€¢ng Web: {total_web})",
                            "WARNING",
                        )

                    probe_summary = _portal_position_probe_summary(portal_position_probe)
                    logger.info("[PortalDrift] final_summary=%s", probe_summary)
                    behavior_bot.record_stage(
                        "portal_position_assessment",
                        outcome="success",
                        detail=(
                            f"matched={probe_summary.get('matched', 0)}; "
                            f"moved={probe_summary.get('moved_page', 0)}; "
                            f"drift_ratio={probe_summary.get('drift_ratio', 0.0)}; "
                            f"max_page_delta={probe_summary.get('max_page_delta', 0)}"
                        ),
                        page=page_num,
                        extra=probe_summary,
                    )
                    if int(probe_summary.get("matched", 0) or 0) > 0:
                        notify_user(
                            f"[PortalDrift] matched={probe_summary.get('matched', 0)} | moved={probe_summary.get('moved_page', 0)} | drift={probe_summary.get('drift_ratio', 0.0)} | max_delta={probe_summary.get('max_page_delta', 0)}",
                            "INFO",
                        )
                    portal_surface_terminal_reached = True
                    portal_surface_terminal_reason = "no_next_terminal_confirmed"
                    notify_user("ÄÃ£ quÃ©t háº¿t táº¥t cáº£ trang há»£p lá»‡.", "SUCCESS")
                    break

            portal_surface_scan_complete = False
            if not resume_download_only:
                portal_total_snapshot = _safe_int(state.get("total_tasks", 0), 0)
                portal_seen_snapshot = _safe_int(state.get("portal_seen_total", 0), 0)
                portal_pages_snapshot = _safe_int(state.get("portal_total_pages", 0), 0)
                last_page_snapshot = _safe_int(state.get("last_scraped_page", 0), 0)
                portal_page_slack = max(int(page_size_hint or 10), 1)
                portal_surface_has_rows = bool(
                    current_portal_surface_signatures
                    or current_portal_surface_portal_ids
                    or current_portal_surface_keys
                )
                portal_surface_total_complete = bool(
                    portal_total_snapshot > 0
                    and portal_seen_snapshot >= portal_total_snapshot
                )
                portal_surface_terminal_complete = bool(
                    portal_surface_terminal_reached
                    and (
                        portal_pages_snapshot <= 0
                        or last_page_snapshot >= max(1, portal_pages_snapshot - 1)
                    )
                    and (
                        portal_total_snapshot <= 0
                        or portal_seen_snapshot
                        >= max(1, portal_total_snapshot - portal_page_slack)
                    )
                )
                portal_surface_scan_complete = bool(
                    requested_page_limit <= 0
                    and portal_surface_has_rows
                    and (
                        portal_surface_total_complete
                        or portal_surface_terminal_complete
                    )
                )
                state["portal_surface_terminal_reached"] = portal_surface_terminal_reached
                state["portal_surface_terminal_reason"] = portal_surface_terminal_reason
                state["portal_surface_scan_complete"] = portal_surface_scan_complete
                logger.info(
                    "[PortalSurface] complete=%s terminal_reached=%s terminal_reason=%s total_complete=%s terminal_complete=%s total=%s seen=%s slack=%s last_page=%s/%s signatures=%s portal_ids=%s keys=%s",
                    portal_surface_scan_complete,
                    portal_surface_terminal_reached,
                    portal_surface_terminal_reason,
                    portal_surface_total_complete,
                    portal_surface_terminal_complete,
                    portal_total_snapshot,
                    portal_seen_snapshot,
                    portal_page_slack,
                    last_page_snapshot,
                    portal_pages_snapshot,
                    len(current_portal_surface_signatures),
                    len(current_portal_surface_portal_ids),
                    len(current_portal_surface_keys),
                )

            # Ã¢â€â‚¬Ã¢â€â‚¬ GÃ¡ÂºÂ¯n Record_ID Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
            if resume_download_only:
                mode1_rows = list(existing_master_rows)
                mode3_rows = list(existing_master_rows)
                mode4_rows = list(existing_master_rows)
                mode_rows_pre = {1: mode1_rows, 3: mode3_rows, 4: mode4_rows}
                export_rows = list(mode_rows_pre.get(primary_mode, mode1_rows))
                logger.info(
                    "[ResumeMode] skip export and reuse existing Excel rows=%s",
                    len(export_rows),
                )
            else:
                now = datetime.now()
                date_prefix = f"{now.strftime('%y')}.{now.month}.{now.strftime('%d')}"
                for i, r in enumerate(all_data, 1):
                    r["Record_ID"] = f"{date_prefix}.{i:03d}.VBDEN"
                _log_business_field_density("scrape_all_data", all_data)
                mode1_rows = _merge_master_and_new_rows(existing_master_rows, all_data)
                if portal_surface_scan_complete:
                    filtered_mode1_rows = _filter_rows_to_portal_surface(
                        mode1_rows,
                        signatures=current_portal_surface_signatures,
                        portal_ids=current_portal_surface_portal_ids,
                        business_keys=current_portal_surface_keys,
                    )
                    if filtered_mode1_rows and len(filtered_mode1_rows) != len(mode1_rows):
                        removed_surface_rows = len(mode1_rows) - len(filtered_mode1_rows)
                        notify_user(
                            f"[PortalSurface] Full portal scan confirmed {len(filtered_mode1_rows)} row(s); pruning {removed_surface_rows} stale local row(s) before export.",
                            "INFO",
                        )
                        logger.info(
                            "[PortalSurface] prune mode1_rows before=%s after=%s removed=%s",
                            len(mode1_rows),
                            len(filtered_mode1_rows),
                            removed_surface_rows,
                        )
                        mode1_rows = filtered_mode1_rows
                mode3_rows = list(mode1_rows)
                mode4_rows = list(all_data)
                _log_business_field_density("mode1_rows_after_merge", mode1_rows)
                _log_business_field_density("mode4_rows_fresh_only", mode4_rows)
                mode_rows_pre = {1: mode1_rows, 3: mode3_rows, 4: mode4_rows}
                export_rows = list(mode_rows_pre.get(primary_mode, mode1_rows))
                _log_business_field_density(f"export_rows_primary_mode_{primary_mode}", export_rows)
                if existing_master_rows:
                    notify_user(
                        f"[ResumeMaster] Export/download from Master Excel: {len(existing_master_rows)} old + {len(all_data)} new = {len(export_rows)} rows.",
                        "INFO",
                    )
                    logger.info(
                        "[ResumeMaster] export_rows=%s old=%s new=%s",
                        len(export_rows),
                        len(existing_master_rows),
                        len(all_data),
                    )

                state["last_stage"] = "Exporting"
                save_checkpoint(checkpoint_file, state)
                logger.info(
                    "[ExportStage] start excel=%s rows=%s primary_mode=%s selected_modes=%s",
                    excel_filename,
                    len(export_rows),
                    primary_mode,
                    selected_modes,
                )
                await export_to_excel_with_filters(
                    export_rows,
                    task_output_dir,
                    excel_filename,
                    _EXCEL_COLUMNS,
                    preserve_missing_active_rows=not portal_surface_scan_complete,
                )
                logger.info(
                    "[ExportStage] main workbook saved excel=%s rows=%s",
                    excel_filename,
                    len(export_rows),
                )
                await _wait_for_cloud_sync_stability(
                    excel_path,
                    cloud_cfg,
                    delay_sec=cloud_excel_delay,
                    label=f"excel export {excel_filename}",
                )
                logger.info("[ExportStage] cloud sync stable excel=%s", excel_filename)
                notify_user(f"[Export] Saved Excel file: {excel_filename}", "SUCCESS")
                mode_export_paths.update(
                    await _export_extra_mode_files(
                        selected_modes=selected_modes,
                        primary_mode=primary_mode,
                        mode5_date_scope=mode5_date_scope,
                        mode_rows=mode_rows_pre,
                        base_excel_name=base_excel_name,
                        task_output_dir=task_output_dir,
                        cloud_cfg=cloud_cfg,
                        cloud_excel_delay=cloud_excel_delay,
                        stage_label="pre_download",
                        preferred_paths=mode_export_paths,
                    )
                )
                if deferred_rewrite_cleanup_files:
                    protected_paths = {
                        os.path.abspath(path)
                        for path in [excel_path, *mode_export_paths.values()]
                        if path
                    }
                    removed_excel = 0
                    for old_excel in deferred_rewrite_cleanup_files:
                        abs_old_excel = os.path.abspath(old_excel)
                        if abs_old_excel in protected_paths or not os.path.exists(old_excel):
                            continue
                        try:
                            os.remove(old_excel)
                            removed_excel += 1
                        except Exception as exc:
                            notify_user(
                                f"[RunMode] Rewrite combo: khong xoa duoc {os.path.basename(old_excel)} ({exc})",
                                "WARNING",
                            )
                    notify_user(
                        f"[RunMode] Rewrite combo: da don {removed_excel}/{len(deferred_rewrite_cleanup_files)} file Excel cu, giu lai cac file mode vua tao.",
                        "INFO",
                    )

            if not resume_download_only:
                # Quy tÃ¡ÂºÂ¯c 1: Popup hÃ¡Â»Âi xÃƒÂ³a file Excel cÃ…Â© (10s)
                if (
                    old_excel_path_to_delete
                    and os.path.exists(old_excel_path_to_delete)
                    and old_excel_path_to_delete != excel_path
                ):

                    def _ask_delete_old() -> bool:
                        return (
                            _run_choice_popup_subprocess(
                                title="Xoa file cu | Delete old file",
                                heading="Da tao file Excel moi! | New Excel file ready.",
                                message="Ban co muon xoa file Excel cu de don dep thu muc khong? | Delete old Excel file to keep folder clean?",
                                buttons=[
                                    {
                                        "text": "XOA FILE CU | DELETE",
                                        "result": "DELETE",
                                        "bg": "#f44336",
                                        "fg": "white",
                                        "width": 13,
                                    },
                                    {
                                        "text": "GIU LAI | KEEP",
                                        "result": "KEEP",
                                        "bg": "#9e9e9e",
                                        "fg": "white",
                                        "width": 13,
                                    },
                                ],
                                default_result="KEEP",
                                timeout_s=10,
                                countdown_template="Tu dong giu lai sau: {seconds}s | Auto keep in: {seconds}s",
                                geometry="360x145+80+80",
                            )
                            == "DELETE"
                        )

                    should_delete_old = await asyncio.get_running_loop().run_in_executor(
                        None, _ask_delete_old
                    )
                    if should_delete_old:
                        try:
                            os.remove(old_excel_path_to_delete)
                            notify_user(
                                f"ÄÃ£ xÃ³a file cÅ©: {os.path.basename(old_excel_path_to_delete)}",
                                "SUCCESS",
                            )
                        except Exception as e:
                            notify_user(f"Lá»—i khi xÃ³a file cÅ©: {e}", "WARNING")
                    else:
                        notify_user("ÄÃ£ giá»¯ láº¡i file Excel cÅ©.", "INFO")

                update_widget(
                    "ÄÃƒ LÆ¯U XONG FILE EXCEL!\n(Báº£ng xÃ¡c nháº­n táº£i file sáº½ hiá»‡n ra...)"
                )

                # Ã¢â€â‚¬Ã¢â€â‚¬ [7] HÃ¡Â»Å½I NGÃ†Â¯Ã¡Â»Å“I DÃƒâ„¢NG CÃƒâ€œ TÃ¡ÂºÂ¢I FILE KHÃƒâ€NG (QUÃƒÂ TRÃƒÅ’NH TÃ¡ÂºÂ M DÃ¡Â»ÂªNG) Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
                notify_user(
                    "Táº¡m dá»«ng: Chá» xÃ¡c nháº­n táº£i file tá»« ngÆ°á»i dÃ¹ng...", "INFO"
                )

                loop = asyncio.get_running_loop()
                download_choice = await loop.run_in_executor(
                    None,
                    lambda: _prompt_download_confirmation_choice(timeout_s=10),
                )
                if download_choice == "2":
                    session_status = "excel_only"
                    session_detail = "user_skipped_download_after_export"
                    notify_user("Nguoi dung chon chi luu Excel, bo qua download.", "INFO")
                    _show_popup(
                        "Bo qua download | Download skipped",
                        "Bot da dung truoc phase download theo lua chon cua nguoi dung.\n\n"
                        "Excel va file report da duoc luu thanh cong.\n\n"
                        "[English] The bot stopped before the download phase by user choice. Excel and report files were saved successfully.",
                    )
                    return excel_path, task_output_dir
                if download_choice == "3":
                    session_status = "cancelled"
                    session_detail = "user_cancelled_download"
                    notify_user("NgÆ°á»i dÃ¹ng chá»n dá»«ng. KhÃ´ng táº£i file.", "INFO")
                    _show_popup(
                        "Da huy tai | Download cancelled",
                        "Tien trinh tai file da bi huy bo boi nguoi dung.\n\n"
                        "File Excel du lieu da duoc luu thanh cong.\n\n"
                        "[English] Download flow was cancelled by user. Data Excel file was saved successfully.",
                    )
                    return excel_path, task_output_dir

            # Ã¢â€â‚¬Ã¢â€â‚¬ [8] BUILD final_rows tÃ¡Â»Â« Excel (ngÃ†Â°Ã¡Â»Âi dÃƒÂ¹ng cÃƒÂ³ thÃ¡Â»Æ’ Ã„â€˜ÃƒÂ£ sÃ¡Â»Â­a) Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
            all_data_by_record: dict[str, dict] = {}
            all_data_by_sig: dict[str, dict] = {}
            all_data_by_trid: dict[str, dict] = {}
            all_data_by_flyid: dict[str, dict] = {}
            for orig in export_rows:
                record_key = _coerce_excel_text(orig.get("Record_ID", ""))
                if record_key and record_key not in all_data_by_record:
                    all_data_by_record[record_key] = orig
                sig_key = _existing_excel_skip_signature(orig)
                if sig_key and sig_key not in all_data_by_sig:
                    all_data_by_sig[sig_key] = orig
                trid_key = _coerce_excel_text(orig.get("tridrecord", ""))
                if trid_key and trid_key not in all_data_by_trid:
                    all_data_by_trid[trid_key] = orig
                flyid_key = _coerce_excel_text(orig.get("flyid", ""))
                if flyid_key and flyid_key not in all_data_by_flyid:
                    all_data_by_flyid[flyid_key] = orig

            final_rows: list = []
            try:
                df_v = read_excel_sheet_with_header_scan(excel_path, sheet_name="Daily_Tasks")
                for _, r_row in df_v.iterrows():
                    excel_row = _excel_series_to_task_row(r_row)
                    record_id = _coerce_excel_text(excel_row.get("Record_ID", ""))
                    source_row = all_data_by_record.get(record_id, {})
                    if not source_row:
                        source_row = all_data_by_sig.get(_existing_excel_skip_signature(r_row), {})
                    if not source_row:
                        trid_key = _coerce_excel_text(excel_row.get("tridrecord", ""))
                        if trid_key:
                            source_row = all_data_by_trid.get(trid_key, {})
                    if not source_row:
                        flyid_key = _coerce_excel_text(excel_row.get("flyid", ""))
                        if flyid_key:
                            source_row = all_data_by_flyid.get(flyid_key, {})
                    final_rows.append(_merge_download_row_with_excel_override(source_row, excel_row))
            except Exception:
                final_rows = export_rows

            pending_bootstrap = _load_pending_queue_bootstrap(final_dir, download_root_tag)
            if pending_bootstrap.get("rows"):
                before_pending_merge = len(final_rows)
                final_rows = _merge_master_and_new_rows(pending_bootstrap["rows"], final_rows)
                state["pending_queue_count"] = int(pending_bootstrap.get("queue_count", 0) or 0)
                state["pending_retry_count"] = int(pending_bootstrap.get("retry_count", 0) or 0)
                state["pending_resolution_count"] = int(
                    pending_bootstrap.get("resolution_count", 0) or 0
                )
                save_checkpoint(checkpoint_file, state)
                notify_user(
                    (
                        f"[PendingQueue] Nap {pending_bootstrap.get('queue_count', 0)} ho so pending "
                        f"(retry={pending_bootstrap.get('retry_count', 0)}, "
                        f"resolution={pending_bootstrap.get('resolution_count', 0)})."
                    ),
                    "INFO",
                )
                logger.info(
                    "[PendingQueue] merged pending rows queue=%s retry=%s resolution=%s rows_before=%s rows_after=%s reasons=%s",
                    pending_bootstrap.get("queue_count", 0),
                    pending_bootstrap.get("retry_count", 0),
                    pending_bootstrap.get("resolution_count", 0),
                    before_pending_merge,
                    len(final_rows),
                    pending_bootstrap.get("reason_counts", {}),
                )
            else:
                state["pending_queue_count"] = 0
                state["pending_retry_count"] = 0
                state["pending_resolution_count"] = 0
                pending_bootstrap = {
                    "rows": [],
                    "record_ids": set(),
                    "symbols": set(),
                    "signatures": set(),
                    "portal_ids": set(),
                    "business_keys": set(),
                    "priority_by_key": {},
                    "queue_count": 0,
                    "retry_count": 0,
                    "resolution_count": 0,
                    "reason_counts": {},
                }

            if portal_surface_scan_complete:
                filtered_final_rows = []
                for candidate in final_rows:
                    if _row_matches_portal_surface(
                        candidate,
                        signatures=current_portal_surface_signatures,
                        portal_ids=current_portal_surface_portal_ids,
                        business_keys=current_portal_surface_keys,
                    ) or _pending_force_include_row(candidate, pending_bootstrap):
                        filtered_final_rows.append(candidate)
                if filtered_final_rows and len(filtered_final_rows) != len(final_rows):
                    removed_surface_rows = len(final_rows) - len(filtered_final_rows)
                    notify_user(
                        f"[PortalSurface] Download/final export queue prune {len(final_rows)} -> {len(filtered_final_rows)} row(s) by current portal surface.",
                        "INFO",
                    )
                    logger.info(
                        "[PortalSurface] prune final_rows before=%s after=%s removed=%s",
                        len(final_rows),
                        len(filtered_final_rows),
                        removed_surface_rows,
                    )
                    final_rows = filtered_final_rows

            if _date_scope_enabled(date_scope):
                before_scope_filter = len(final_rows)
                scoped_rows = []
                for item in final_rows:
                    keep_row, scope_info = _row_matches_date_scope(item, date_scope)
                    if keep_row:
                        scoped_rows.append(item)
                    else:
                        logger.info(
                            "[DateScope] skip download row record=%s status=%s ngay_den=%s",
                            item.get("Record_ID", ""),
                            scope_info.get("status", ""),
                            scope_info.get("date", "") or scope_info.get("raw", ""),
                        )
                final_rows = scoped_rows
                if before_scope_filter != len(final_rows):
                    notify_user(
                        f"[DateScope] Download queue loc {before_scope_filter} -> {len(final_rows)} dong theo Ngay den.",
                        "INFO",
                    )

            final_rows_full = list(final_rows)

            processed_delete_rows: list = []
            try:
                df_processed_v = read_excel_sheet_with_header_scan(
                    excel_path, sheet_name="VB Ä‘Ã£ xá»­ lÃ½"
                )
                for _, p_row in df_processed_v.iterrows():
                    delete_value = _row_delete_data_value(p_row)
                    if not is_checkbox_checked(delete_value):
                        continue

                    record_id = _excel_series_text(p_row, "Record ID", "Record_ID", "record_id")
                    excel_meta = _parse_bot_metadata(_excel_series_text(p_row, "Bot_Metadata"))
                    source_row = all_data_by_record.get(record_id, {})
                    if not source_row:
                        source_row = all_data_by_sig.get(_existing_excel_skip_signature(p_row), {})
                    if not source_row:
                        trid_key = (
                            _excel_series_text(p_row, "tridrecord")
                            or _coerce_excel_text(excel_meta.get("tridrecord", ""))
                        )
                        if trid_key:
                            source_row = all_data_by_trid.get(_coerce_excel_text(trid_key), {})
                    if not source_row:
                        flyid_key = (
                            _excel_series_text(p_row, "flyid")
                            or _coerce_excel_text(excel_meta.get("flyid", ""))
                        )
                        if flyid_key:
                            source_row = all_data_by_flyid.get(_coerce_excel_text(flyid_key), {})
                    source_meta = _parse_bot_metadata(source_row.get("Bot_Metadata", "{}"))
                    trid_value = (
                        _excel_series_text(p_row, "tridrecord")
                        or _coerce_excel_text(excel_meta.get("tridrecord", ""))
                        or _coerce_excel_text(source_row.get("tridrecord", ""))
                        or _coerce_excel_text(source_meta.get("tridrecord", ""))
                    )
                    fly_value = (
                        _excel_series_text(p_row, "flyid")
                        or _coerce_excel_text(excel_meta.get("flyid", ""))
                        or _coerce_excel_text(source_row.get("flyid", ""))
                        or _coerce_excel_text(source_meta.get("flyid", ""))
                    )
                    processed_delete_rows.append(
                        {
                            "Record_ID": record_id,
                            "so_den": _excel_series_text(
                                p_row,
                                "Sá»‘ Ä‘áº¿n",
                                "so_den",
                                "so_den_col",
                                "SÃ¡Â»â€˜ Ã„â€˜Ã¡ÂºÂ¿n",
                            ),
                            "so_ky_hieu_col": _excel_series_text(
                                p_row,
                                "kÃ½ hiá»‡u",
                                "Sá»‘ kÃ½ hiá»‡u",
                                "so_ky_hieu_col",
                                "so_ky_hieu",
                                "SÃ¡Â»â€˜ kÃƒÂ½ hiÃ¡Â»â€¡u",
                            ),
                            "ngay_van_ban_col": _excel_series_text(
                                p_row,
                                "ngÃ y ban hÃ nh",
                                "NgÃ y ban hÃ nh",
                                "ngay_van_ban_col",
                                "NgÃƒÂ y ban hÃƒÂ nh",
                            ),
                            "ngay_den_col": _excel_series_text(
                                p_row,
                                "ngay_den_col",
                                "ngÃ y Ä‘áº¿n",
                                "NgÃ y Ä‘áº¿n",
                                "NgÃƒÂ y Ã„â€˜Ã¡ÂºÂ¿n",
                            ),
                            "don_vi_ban_hanh_col": _excel_series_text(
                                p_row,
                                "cÆ¡ quan ban hÃ nh",
                                "CÆ¡ quan ban hÃ nh",
                                "don_vi_ban_hanh_col",
                                "don_vi_ban_hanh",
                                "CÃ†Â¡ quan ban hÃƒÂ nh",
                            ),
                            "trich_yeu_col": _excel_series_text(
                                p_row,
                                "trÃ­ch yáº¿u",
                                "TrÃ­ch yáº¿u",
                                "trich_yeu_col",
                                "trich_yeu",
                                "TrÃƒÂ­ch yÃ¡ÂºÂ¿u",
                            ),
                            "tra_lai_vb_col": _excel_series_text(
                                p_row,
                                "Tráº£ láº¡i VB",
                                "Tra lai VB",
                                "tra_lai_vb_col",
                            ),
                            "chuyen_xu_ly_col": _excel_series_text(
                                p_row,
                                "Chuyá»ƒn xá»­ lÃ½",
                                "Chuyen xu ly",
                                "Chuyá»ƒn vÄƒn báº£n",
                                "chuyen_xu_ly_col",
                                "chuyen_van_ban_col",
                            ),
                            "van_ban_tra_loi_col": _excel_series_text(
                                p_row,
                                "VÄƒn báº£n tráº£ lá»i",
                                "Van ban tra loi",
                                "van_ban_tra_loi_col",
                            ),
                            "tracelog": _excel_tracelog_text(p_row),
                            "Bot_Metadata": (
                                json.dumps(excel_meta or source_meta, ensure_ascii=False)
                                if (excel_meta or source_meta)
                                else "{}"
                            ),
                            "download_path": _excel_download_path_text(p_row),
                            "delete_data": delete_value,
                            "Xoá dữ liệu": delete_value,
                            "XoÃ¡ dá»¯ liá»‡u": delete_value,
                            "tridrecord": trid_value,
                            "flyid": fly_value,
                            "_source_sheet": "VB Ä‘Ã£ xá»­ lÃ½",
                        }
                    )
            except Exception as exc:
                logger.debug("[DeleteData] Skip processed sheet scan: %s", exc)

            # Ã¢â€â‚¬Ã¢â€â‚¬ [9] DOWNLOAD LOOP (QUÃƒÂ TRÃƒÅ’NH DOWNLOAD THÃ¡Â»Â°C TÃ¡ÂºÂ¾) Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
            state["last_stage"] = "Downloading"
            save_checkpoint(checkpoint_file, state)
            notify_user("Báº¯t Ä‘áº§u tiáº¿n trÃ¬nh táº£i file váº­t lÃ½...", "INFO")

            if processed_delete_rows:
                history_deleted = 0
                history_missing = 0
                notify_user(
                    f"[DeleteData] VB Ä‘Ã£ xá»­ lÃ½: phÃ¡t hiá»‡n {len(processed_delete_rows)} dÃ²ng tick xoÃ¡ dá»¯ liá»‡u.",
                    "INFO",
                )
                for history_row in processed_delete_rows:
                    history_symbol = history_row.get("so_ky_hieu_col", "NoSymbol")
                    history_agency = history_row.get("don_vi_ban_hanh_col", "Unknown")
                    history_year_tag = download_root_tag
                    history_year_folder = os.path.join(
                        final_dir,
                        history_year_tag,
                        _download_agency_folder_name(
                            history_agency,
                            history_symbol,
                            max_len=50,
                        ),
                    )
                    history_doc_folder_name, _ = _build_document_name_parts(
                        history_row, history_symbol
                    )
                    history_document_folder = os.path.join(
                        history_year_folder, history_doc_folder_name
                    )
                    deleted_targets = _purge_previous_download_artifacts(
                        history_row,
                        final_dir,
                        history_year_tag,
                        history_document_folder,
                    )
                    if deleted_targets:
                        history_deleted += len(deleted_targets)
                        notify_user(
                            f"[DeleteData] VB Ä‘Ã£ xá»­ lÃ½: Ä‘Ã£ dá»n {len(deleted_targets)} má»¥c cho {history_row.get('Record_ID', '')}.",
                            "INFO",
                        )
                    else:
                        history_missing += 1
                        logger.info(
                            "[DeleteData] VB Ä‘Ã£ xá»­ lÃ½: no old files found for record=%s symbol=%s",
                            history_row.get("Record_ID", ""),
                            history_symbol,
                        )
                notify_user(
                    f"[DeleteData] VB Ä‘Ã£ xá»­ lÃ½: hoÃ n táº¥t dá»n {history_deleted} má»¥c; khÃ´ng tháº¥y file cÅ© cho {history_missing} dÃ²ng.",
                    "INFO",
                )

            # Download only rows that still exist in the current scrape surface
            # (matched by primary identity: so_den + so_ky_hieu).
            current_scrape_signatures: set[str] = set(current_portal_surface_signatures)
            current_scrape_portal_ids: set[str] = set(current_portal_surface_portal_ids)
            current_scrape_keys: set[tuple[str, str]] = set(current_portal_surface_keys)
            forced_record_ids = _runtime_forced_download_record_ids()
            forced_symbols = _runtime_forced_download_symbols()
            if not (current_scrape_signatures or current_scrape_portal_ids or current_scrape_keys):
                for scraped in all_data:
                    _remember_row_on_portal_surface(
                        scraped,
                        signatures=current_scrape_signatures,
                        portal_ids=current_scrape_portal_ids,
                        business_keys=current_scrape_keys,
                    )
            if current_scrape_signatures or current_scrape_portal_ids or current_scrape_keys:
                before_scrape_filter = len(final_rows)
                scoped_download_rows: list[dict] = []
                for item in final_rows:
                    item_sig = _existing_excel_skip_signature(item)
                    item_portal_id = _coerce_excel_text(item.get("tridrecord")) or _coerce_excel_text(
                        item.get("flyid")
                    )
                    key_so_den = _normalize(str(item.get("so_den", "") or ""))
                    key_symbol = _normalize(str(item.get("so_ky_hieu_col", "") or ""))
                    record_id = str(item.get("Record_ID", "") or "").strip()
                    if (
                        item_sig
                        and item_sig in current_scrape_signatures
                    ) or (
                        item_portal_id
                        and item_portal_id in current_scrape_portal_ids
                    ) or ((key_so_den, key_symbol) in current_scrape_keys):
                        scoped_download_rows.append(item)
                    elif record_id and record_id in forced_record_ids:
                        logger.info(
                            "[DownloadScopeOverride] force include by record_id: record=%s trid=%s symbol=%s so_den=%s",
                            record_id,
                            item_portal_id,
                            item.get("so_ky_hieu_col", ""),
                            item.get("so_den", ""),
                        )
                        scoped_download_rows.append(item)
                    elif key_symbol and key_symbol in forced_symbols:
                        logger.info(
                            "[DownloadScopeOverride] force include by symbol: record=%s trid=%s symbol=%s so_den=%s",
                            record_id,
                            item_portal_id,
                            item.get("so_ky_hieu_col", ""),
                            item.get("so_den", ""),
                        )
                        scoped_download_rows.append(item)
                    elif _pending_force_include_row(item, pending_bootstrap):
                        logger.info(
                            "[DownloadScopeOverride] force include by pending queue: record=%s trid=%s symbol=%s so_den=%s",
                            record_id,
                            item_portal_id,
                            item.get("so_ky_hieu_col", ""),
                            item.get("so_den", ""),
                        )
                        scoped_download_rows.append(item)
                    else:
                        logger.info(
                            "[DownloadScope] skip row not in current scrape set: record=%s trid=%s symbol=%s so_den=%s",
                            item.get("Record_ID", ""),
                            item_portal_id,
                            item.get("so_ky_hieu_col", ""),
                            item.get("so_den", ""),
                        )
                final_rows = scoped_download_rows
                if before_scrape_filter != len(final_rows):
                    notify_user(
                        f"[DownloadScope] Loc queue theo portal_id + so_den+so_ky_hieu cua scrape hien tai: "
                        f"{before_scrape_filter} -> {len(final_rows)} dong.",
                        "INFO",
                    )
                scope_preview = []
                for scoped in final_rows[:20]:
                    scope_preview.append(
                        {
                            "record": str(scoped.get("Record_ID", "") or "").strip(),
                            "so_den": str(scoped.get("so_den", "") or "").strip(),
                            "symbol": str(scoped.get("so_ky_hieu_col", "") or "").strip(),
                            "trid": _coerce_excel_text(scoped.get("tridrecord"))
                            or _coerce_excel_text(scoped.get("flyid")),
                        }
                    )
                logger.info(
                    "[DownloadScope] active rows=%s forced_record_ids=%s forced_symbols=%s preview=%s",
                    len(final_rows),
                    sorted(forced_record_ids),
                    sorted(forced_symbols),
                    scope_preview,
                )

            pending_retry_scope_enabled = bool(pending_bootstrap.get("queue_count", 0))
            if pending_retry_scope_enabled:
                before_retry_scope = len(final_rows)
                focused_retry_rows: list[dict] = []
                pending_rows_kept = 0
                new_rows_kept = 0
                for item in final_rows:
                    record_id = str(item.get("Record_ID", "") or "").strip()
                    symbol_key = _normalize(str(item.get("so_ky_hieu_col", "") or ""))
                    processed_identity = (
                        _coerce_excel_text(item.get("tridrecord"))
                        or _coerce_excel_text(item.get("flyid"))
                        or record_id
                    )
                    is_pending_retry_row = _pending_force_include_row(item, pending_bootstrap)
                    is_forced_row = bool(
                        (record_id and record_id in forced_record_ids)
                        or (symbol_key and symbol_key in forced_symbols)
                    )
                    is_new_unprocessed_row = bool(processed_identity) and (
                        processed_identity not in processed_ids
                    )
                    if is_pending_retry_row or is_forced_row or is_new_unprocessed_row:
                        focused_retry_rows.append(item)
                        if is_pending_retry_row:
                            pending_rows_kept += 1
                        if is_new_unprocessed_row:
                            new_rows_kept += 1
                if focused_retry_rows and len(focused_retry_rows) != len(final_rows):
                    final_rows = focused_retry_rows
                    notify_user(
                        (
                            f"[PendingQueue] Retry-scope focus {before_retry_scope} -> {len(final_rows)} dong "
                            f"(pending={pending_rows_kept}, new={new_rows_kept})."
                        ),
                        "INFO",
                    )
                    logger.info(
                        "[PendingQueue] retry-scope focus before=%s after=%s pending=%s new_unprocessed=%s "
                        "forced_record_ids=%s forced_symbols=%s",
                        before_retry_scope,
                        len(final_rows),
                        pending_rows_kept,
                        new_rows_kept,
                        sorted(forced_record_ids),
                        sorted(forced_symbols),
                    )

            # Set DataTable vÃ¡Â»Â page size tÃ¡Â»â€˜i Ã„â€˜a Ã¢â‚¬â€ tÃ¡ÂºÂ¥t cÃ¡ÂºÂ£ row visible trong DOM
            # (TÃ¡ÂºÂ§ng 3 Ã‚Â· JS) Ã¢â‚¬â€ wrap try vÃƒÂ¬ mÃ¡Â»â„¢t sÃ¡Â»â€˜ phiÃƒÂªn bÃ¡ÂºÂ£n DataTable cÃ…Â© khÃƒÂ´ng hÃ¡Â»â€” trÃ¡Â»Â£
            logger.info(
                "[DownloadPrep] Keeping original DataTable paging to preserve row/page mapping."
            )
            if await _set_datatable_page_length(data_frame, "#dt_basic", 10):
                logger.info("[DownloadPrep] Restored DataTable page length=10 before row lookup.")
            else:
                logger.warning(
                    "[DownloadPrep] Could not restore DataTable page length=10; fail-safe row guard remains active."
                )

            dl_count = err_count = skip_count = 0
            all_task_data: list = []
            dl_start = time.time()
            browser_lost = False
            stop_all_on_error = _runtime_stop_all_on_error(default=True)
            new_portal_download_failure_streak = 0
            new_portal_download_failure_limit = 0
            systemic_download_failure_streak = 0
            systemic_download_failure_limit = 5
            requested_download_limit = _runtime_download_limit(0)
            logger.info("[FailFast] stop_all_on_error=%s", stop_all_on_error)
            if requested_download_limit > 0:
                notify_user(
                    f"[RunLimit] Download run se dung sau {requested_download_limit} row(s).",
                    "INFO",
                )
            doc_retry_max_base = max(
                1,
                min(_safe_int(dl_cfg.get("max_document_attempts", 3), 3), 6),
            )

            def _is_retryable_doc_error(error_text: str) -> bool:
                text = str(error_text or "").lower()
                if not text:
                    return False
                retry_markers = (
                    "popup mismatch",
                    "browser did not emit a download event",
                    "could not find the download button",
                    "silent click timeout",
                    "no dialog/download signal",
                    "timeout",
                    "network",
                    "lag",
                    "tải",
                )
                hard_stop_markers = (
                    "browser/page đã đóng",
                    "browser/page da dong",
                    "fatal",
                    "permission denied",
                )
                if any(marker in text for marker in hard_stop_markers):
                    return False
                return any(marker in text for marker in retry_markers)

            def _is_primary_popup_mismatch(error_text: str) -> bool:
                text = str(error_text or "").lower()
                if "popup mismatch" not in text:
                    return False
                return any(
                    marker in text
                    for marker in (
                        "thiếu cặp định danh chính",
                        "thieu cap dinh danh chinh",
                        "so_den_hit=",
                        "so_ky_hieu_hit=",
                    )
                )

            def _doc_retry_delay_s(attempt_index: int) -> float:
                latency = _runtime_web_latency_snapshot()
                p75 = float(latency.get("p75", 0.0) or 0.0)
                base = 1.2 + (max(1, attempt_index) * 0.9)
                if p75 >= 2.5:
                    base += 1.0
                if p75 >= 4.0:
                    base += 1.5
                return round(max(0.4, min(base, 10.0)), 2)

            def _is_systemic_download_error(error_text: str, row_payload: Optional[dict] = None) -> bool:
                raw_text = str(error_text or "")
                if not raw_text:
                    return False
                text_variants: list[str] = []
                probe = raw_text
                for _ in range(3):
                    if probe and probe not in text_variants:
                        text_variants.append(probe)
                    try:
                        repaired = probe.encode("latin1", errors="ignore").decode(
                            "utf-8",
                            errors="ignore",
                        )
                    except Exception:
                        break
                    if not repaired or repaired == probe:
                        break
                    probe = repaired
                lowered_variants = [item.lower() for item in text_variants if item]
                normalized_variants = [_normalize(item) for item in text_variants if item]
                markers = (
                    "không tìm thấy dòng",
                    "khong tim thay dong",
                    "all fallback layers failed",
                    "fuzzyfind",
                    "portalsearch",
                    "popup mismatch",
                    "portal inbox recovery failed",
                    "portalinboxrecoveryfailed",
                    "chromewebdata",
                    "errnetworkiosuspended",
                    "thiếu dữ liệu đối chiếu",
                    "thieu du lieu doi chieu",
                    "thiếu cặp định danh",
                    "thieu cap dinh danh",
                    "row resolve failed",
                    "row-resolve failed",
                    "download/row-resolve failures",
                )
                normalized_markers = tuple(_normalize(marker) for marker in markers)
                if not any(
                    marker in variant
                    for variant in lowered_variants
                    for marker in markers
                ) and not any(
                    marker in variant
                    for variant in normalized_variants
                    for marker in normalized_markers
                ):
                    if isinstance(row_payload, dict):
                        so_den_text = str(row_payload.get("so_den", "") or "").strip()
                        symbol_text = str(row_payload.get("so_ky_hieu_col", "") or "").strip()
                        generic_markers = ("''", "not found", "tim thay", "fallback", "resolve", "search")
                        if (not so_den_text and not symbol_text) and any(
                            marker in variant
                            for variant in lowered_variants + normalized_variants
                            for marker in generic_markers
                        ):
                            return True
                    return False
                if any("popup mismatch" in variant for variant in lowered_variants + normalized_variants):
                    return True
                if isinstance(row_payload, dict):
                    so_den_text = str(row_payload.get("so_den", "") or "").strip()
                    symbol_text = str(row_payload.get("so_ky_hieu_col", "") or "").strip()
                    if not so_den_text and not symbol_text:
                        return True
                return True

            def _is_critical_portal_state_error(error_text: str) -> bool:
                text = _normalize_soft_compare(str(error_text or ""))
                if not text:
                    return False
                markers = (
                    "portalinboxrecoveryfailedbeforerowlookup",
                    "portalinboxrecoveryfailed",
                    "chromewebdata",
                    "chromeerror",
                    "errnetworkiosuspended",
                    "networkiosuspended",
                )
                return any(marker in text for marker in markers)

            def _abort_run_on_error(error_text: str, row_payload: Optional[dict] = None) -> None:
                if not stop_all_on_error:
                    return
                record_id = ""
                symbol_name = ""
                if isinstance(row_payload, dict):
                    record_id = str(row_payload.get("Record_ID", "") or "").strip()
                    symbol_name = str(row_payload.get("so_ky_hieu_col", "") or "").strip()
                detail = str(error_text or "unknown_error")
                marker = (
                    f"record={record_id or 'n/a'} | symbol={symbol_name or 'n/a'}"
                )
                state["last_stage"] = "FatalError"
                state["last_error"] = f"{detail} | {marker}"
                state["last_error_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                save_checkpoint(checkpoint_file, state)
                logger.error(
                    "[FailFast] Stop-all triggered: %s | %s",
                    detail,
                    marker,
                )
                notify_user(
                    f"STOP ALL: gap loi, dung toan bo task ngay. {detail}",
                    "ERROR",
                )
                raise _HardStopAllError(f"{detail} | {marker}")

            download_rows_all = sorted(
                final_rows,
                key=lambda item: (
                    int(pending_bootstrap.get("priority_by_key", {}).get(_row_merge_identity_key(item), 0) or 0),
                    _coerce_page_number(item.get("page_scraped"))
                    or ((_coerce_nonneg_int(item.get("raw_row_order")) or -1) // 10) + 1,
                    (
                        _coerce_nonneg_int(item.get("page_row_index"))
                        if _coerce_nonneg_int(item.get("page_row_index")) is not None
                        else ((_coerce_nonneg_int(item.get("raw_row_order")) or -1) % 10)
                    ),
                    _coerce_nonneg_int(item.get("raw_row_order")) or 0,
                ),
                reverse=True,
            )
            download_total_all = len(download_rows_all)
            download_resume_offset = 0
            if resume_requested and resume_plan.get("enabled") and resume_plan.get("phase") == "download":
                resume_backtrack = max(0, _safe_int(resume_plan.get("download_backtrack", 3), 3))
                resume_start = max(
                    1,
                    _safe_int(
                        resume_plan.get(
                            "download_resume_start",
                            resume_plan.get("download_cursor", 1),
                        ),
                        1,
                    ),
                )
                resume_signature = str(resume_plan.get("signature", "") or "").strip()
                resume_record_id = str(resume_plan.get("record_id", "") or "").strip()
                matched_resume_index = None
                matched_resume_reason = ""
                if resume_signature:
                    for idx, item in enumerate(download_rows_all):
                        if _download_signature(item) == resume_signature:
                            matched_resume_index = idx
                            matched_resume_reason = "signature"
                            break
                if matched_resume_index is None and resume_record_id:
                    for idx, item in enumerate(download_rows_all):
                        if str(item.get("Record_ID", "") or "").strip() == resume_record_id:
                            matched_resume_index = idx
                            matched_resume_reason = "record_id"
                            break
                if matched_resume_index is not None:
                    resume_start = max(1, (matched_resume_index + 1) - resume_backtrack)
                    logger.info(
                        "[ResumeMode] aligned download resume via %s matched_index=%s start=%s total=%s record=%s",
                        matched_resume_reason,
                        matched_resume_index + 1,
                        resume_start,
                        download_total_all,
                        resume_record_id,
                    )
                elif resume_signature or resume_record_id:
                    logger.warning(
                        "[ResumeMode] resume anchor not found in current download queue; fallback numeric start=%s total=%s record=%s",
                        resume_start,
                        download_total_all,
                        resume_record_id,
                    )
                if resume_start > download_total_all:
                    resume_start = max(1, download_total_all)
                download_resume_offset = max(0, resume_start - 1)
                if download_resume_offset > 0:
                    notify_user(
                        f"[ResumeMode] Download queue se noi tiep tu dong {resume_start}/{download_total_all}.",
                        "INFO",
                    )
                    logger.info(
                        "[ResumeMode] download resume start=%s total=%s cursor=%s offset=%s",
                        resume_start,
                        download_total_all,
                        resume_plan.get("download_cursor", 0),
                        download_resume_offset,
                    )
            download_rows = download_rows_all[download_resume_offset:]
            logger.info(
                "[DownloadOrder] Optimized row order by page_scraped DESC to avoid random page jumps."
            )
            parallel_rules = _parallel_download_rules()
            parallel_prefetch_enabled = (
                _safe_bool(parallel_rules.get("enabled", True), True)
                and portal_strategy == "new_portal"
                and not bool(headless)
                and (
                    not _safe_bool(parallel_rules.get("only_continue_mode", True), True)
                    or primary_mode == 1
                )
                and (
                    not _safe_bool(parallel_rules.get("require_existing_excel", True), True)
                    or bool(existing_master_rows)
                )
            )
            parallel_prefetch_target = (
                _parallel_prefetch_target_tabs() if parallel_prefetch_enabled else 1
            )
            if portal_strategy == "new_portal" and bool(headless):
                logger.info(
                    "[ParallelPrefetch] disabled for headless NEW PORTAL; fallback to live download flow."
                )
            parallel_prefetch_cache: dict[str, dict] = {}
            logger.info(
                "[ParallelPrefetch] enabled=%s target_tabs=%s existing_master_rows=%s primary_mode=%s portal=%s latency=%s",
                parallel_prefetch_enabled,
                parallel_prefetch_target,
                len(existing_master_rows),
                primary_mode,
                portal_strategy,
                _runtime_web_latency_snapshot(),
            )

            for idx, row in enumerate(download_rows, 1):
                absolute_idx = download_resume_offset + idx
                if requested_download_limit > 0 and idx > requested_download_limit:
                    notify_user(
                        f"[RunLimit] Da hoan tat gioi han {requested_download_limit} row(s) download. Dung theo yeu cau.",
                        "SUCCESS",
                    )
                    logger.info(
                        "[RunLimit] stop after requested download rows=%s",
                        requested_download_limit,
                    )
                    break
                state["last_stage"] = "Downloading"
                state["download_cursor"] = absolute_idx
                state["download_total"] = download_total_all
                state["current_record_id"] = row.get("Record_ID", "")
                state["current_symbol"] = row.get("so_ky_hieu_col", "")
                state["current_tridrecord"] = row.get("tridrecord", "")
                state["current_signature"] = _download_signature(row)
                save_checkpoint(checkpoint_file, state)
                _raise_if_graceful_stop_requested(
                    stop_request_path=stop_request_path,
                    state=state,
                    checkpoint_file=checkpoint_file,
                    phase="Downloading",
                    record_id=str(row.get("Record_ID", "") or ""),
                    symbol=str(row.get("so_ky_hieu_col", "") or ""),
                )

                if not _browser_alive(actual_page):
                    browser_lost = True
                    state["last_stage"] = "BrowserClosed"
                    save_checkpoint(checkpoint_file, state)
                    notify_user(
                        "Browser/page Ã„â€˜ÃƒÂ£ Ã„â€˜ÃƒÂ³ng bÃ¡ÂºÂ¥t ngÃ¡Â»Â. DÃ¡Â»Â«ng sÃ¡Â»â€ºm Ã„â€˜Ã¡Â»Æ’ giÃ¡Â»Â¯ checkpoint.",
                        "ERROR",
                    )
                    _abort_run_on_error("browser/page closed unexpectedly", row)
                    break

                symbol = row.get("so_ky_hieu_col", "NoSymbol")
                agency = row.get("don_vi_ban_hanh_col", "Unknown")
                trid = row.get("tridrecord", "")
                record_id = row.get("Record_ID", "")
                actual_err = ""
                prefetched_key = _parallel_prefetch_row_key(row)
                if parallel_prefetch_enabled:
                    try:
                        await _prime_new_portal_prefetch_queue(
                            actual_page=actual_page,
                            data_frame=data_frame,
                            rows=download_rows,
                            start_index=idx - 1,
                            cache=parallel_prefetch_cache,
                            collector=behavior_bot,
                            portal_info=selected_portal,
                            target_tabs=parallel_prefetch_target,
                        )
                    except Exception as exc:
                        logger.warning("[ParallelPrefetch] queue prime failed: %s", exc)
                prefetched_payload = parallel_prefetch_cache.pop(prefetched_key, None)

                # Widget tiÃ¡ÂºÂ¿n Ã„â€˜Ã¡Â»â„¢ download
                elapsed = int(time.time() - dl_start)
                m_el, s_el = divmod(elapsed, 60)
                remaining = max(0, download_total_all - absolute_idx)
                avg = elapsed / idx if idx > 0 else 0
                m_eta, s_eta = divmod(int(remaining * avg), 60)
                download_status = f"Tai file {absolute_idx}/{download_total_all}"
                download_handled = dl_count + skip_count + err_count
                portal_total_snapshot = _safe_int(state.get("total_tasks", 0), 0)
                portal_seen_snapshot = _safe_int(
                    state.get("portal_seen_total", download_total_all), download_total_all
                )
                portal_page_total_snapshot = _safe_int(state.get("portal_total_pages", 0), 0)
                update_widget(
                    f"TÃ¡ÂºÂ£i File: {absolute_idx}/{download_total_all}\nID: {record_id} Ã¢â‚¬â€ {symbol}\n"
                    f"OK: {dl_count} | Skip: {skip_count} | LÃ¡Â»â€”i: {err_count}\n"
                    f"Time: {m_el:02d}:{s_el:02d} | ETA: {m_eta:02d}:{s_eta:02d}",
                    mode="determinate",
                    val=absolute_idx,
                    maximum=max(download_total_all, 1),
                    stage="Tai file / Download",
                    status=download_status,
                    detail=(
                        f"Download {absolute_idx}/{download_total_all} | Record: {record_id} | Symbol: {symbol} | Agency: {agency} "
                        f"| OK: {dl_count} | Skip: {skip_count} | Error: {err_count} "
                        f"| ETA: {m_eta:02d}:{s_eta:02d}"
                    ),
                    level="INFO",
                    emit_toast=True,
                    context={
                        "record_id": record_id,
                        "symbol": symbol,
                        "agency": agency,
                        "portal_total_text": str(
                            portal_total_snapshot if portal_total_snapshot > 0 else len(final_rows)
                        ),
                        "portal_current": portal_seen_snapshot,
                        "portal_seen_count": portal_seen_snapshot,
                        "page_current": _safe_int(state.get("last_scraped_page", 0), 0),
                        "page_total_text": str(
                            portal_page_total_snapshot if portal_page_total_snapshot > 0 else ""
                        ),
                        "ok_count": dl_count,
                        "skip_count": skip_count,
                        "error_count": err_count,
                        "download_handled_count": download_handled,
                        "eta_text": f"{m_eta:02d}:{s_eta:02d}",
                        "download_wait_text": "",
                        "download_signal": "",
                    },
                )

                delete_requested = is_checkbox_checked(_row_delete_data_value(row))
                # final_dir da la root theo portal branch; toan bo folder VB, manifest va file download
                # ben duoi se di dung luong cua portal dang chay.
                year_tag = download_root_tag
                resolved_agency_name = _row_resolved_download_agency_name(row)
                pending_resolution_required = not bool(resolved_agency_name)
                agency_folder_name = _download_agency_folder_name(
                    agency,
                    symbol,
                    max_len=50,
                )
                year_folder = os.path.join(
                    final_dir,
                    year_tag,
                    agency_folder_name,  # Canonical folder name: full agency, no raw portal suffix drift.
                )
                year_root = os.path.join(os.path.abspath(final_dir), year_tag)
                doc_folder_name, file_base = _build_document_name_parts(row, symbol)
                document_folder = os.path.join(year_folder, doc_folder_name)
                base = file_base
                signature = _download_signature(row)
                manifest_path = _download_manifest_path(document_folder)
                existing_manifest = _read_json_file(manifest_path)
                existing_artifact_path = _find_existing_download_artifact(
                    row,
                    final_dir,
                    year_tag,
                    document_folder,
                    existing_manifest,
                    base,
                )
                artifact_redownload_forced = False
                artifact_reject_reason = ""
                restored_from_pending_queue = False
                restored_pending_msg = ""
                pending_entry = _pending_entry_for_row(final_dir, year_tag, row)
                pending_retry_force_redownload = False
                if existing_artifact_path and not delete_requested and not pending_resolution_required:
                    existing_ext = os.path.splitext(existing_artifact_path)[1] or ".pdf"
                    restore_base = _path_safe_file_base(document_folder, base, existing_ext)
                    restore_target = os.path.join(document_folder, f"{restore_base}{existing_ext}")
                    restored_pending_queue, restored_path, restored_pending_msg = _restore_pending_resolution_candidate(
                        final_dir=final_dir,
                        year_tag=year_tag,
                        row=row,
                        final_path=restore_target,
                    )
                    if restored_pending_queue and restored_path:
                        existing_artifact_path = restored_path
                        manifest_path = _download_manifest_path(os.path.dirname(restored_path))
                        existing_manifest = _read_json_file(manifest_path)
                        notify_user(
                            f"[PendingResolve] {record_id}: {restored_pending_msg}",
                            "INFO",
                        )
                if existing_artifact_path and not delete_requested:
                    sibling_manifest_path = _download_manifest_path(
                        os.path.dirname(existing_artifact_path)
                    )
                    sibling_manifest = _read_json_file(sibling_manifest_path)
                    artifact_reject_reason, artifact_reject_detail = _existing_artifact_reject_reason(
                        row=row,
                        final_dir=final_dir,
                        year_tag=year_tag,
                        candidate_path=existing_artifact_path,
                        manifest_data=sibling_manifest,
                    )
                    if artifact_reject_reason:
                        invalid_path = existing_artifact_path
                        invalid_ext = os.path.splitext(invalid_path)[1] or ".pdf"
                        quarantine_dir = _quarantine_folder(
                            final_dir,
                            year_tag,
                            artifact_reject_reason,
                            row,
                        )
                        quarantine_base = _compose_name(
                            os.path.basename(invalid_path),
                            row.get("Record_ID", ""),
                            max_len=120,
                        )
                        quarantine_path = _build_unique_path(
                            quarantine_dir, quarantine_base, invalid_ext
                        )
                        os.makedirs(quarantine_dir, exist_ok=True)
                        shutil.move(invalid_path, quarantine_path)
                        _write_quarantine_record(
                            quarantine_dir,
                            row,
                            artifact_reject_reason,
                            source_path=quarantine_path,
                            target_path=invalid_path,
                            extra={
                                "previous_manifest": sibling_manifest,
                                "validation_detail": artifact_reject_detail,
                            },
                        )
                        try:
                            if os.path.exists(sibling_manifest_path):
                                os.remove(sibling_manifest_path)
                        except Exception:
                            pass
                        _prune_empty_parent_dirs(os.path.dirname(invalid_path), year_root)
                        await _wait_for_cloud_sync_stability(
                            [
                                quarantine_path,
                                _download_manifest_path(quarantine_dir),
                            ],
                            cloud_cfg,
                            delay_sec=cloud_download_delay,
                            label=f"quarantine invalid existing {os.path.basename(quarantine_path)}",
                        )
                        notify_user(
                            f"[RedownloadGuard] {record_id}: quarantined invalid existing artifact ({artifact_reject_reason}).",
                            "WARNING",
                        )
                        row["tracelog"] = _trace_line_with_file_path(
                            "DOWNLOAD",
                            f"QUARANTINE invalid existing artifact | reason={artifact_reject_reason}",
                            row.get("tracelog", ""),
                            quarantine_path,
                        )
                        existing_artifact_path = ""
                        existing_manifest = {}
                        artifact_redownload_forced = True
                pending_entry = _pending_entry_for_row(final_dir, year_tag, row)
                pending_retry_force_redownload = _pending_entry_force_redownload(
                    pending_entry,
                    current_artifact_path=existing_artifact_path,
                )
                pending_entry_reason = _pending_reason_key(
                    (pending_entry or {}).get("reason", "")
                ) if pending_entry else ""
                pending_queue_path = ""
                if existing_artifact_path and not delete_requested:
                    pending_queue_path = _sync_pending_resolution_state(
                        final_dir,
                        year_tag,
                        row,
                        pending_required=pending_resolution_required,
                        source_path=existing_artifact_path,
                        manifest_path=_download_manifest_path(os.path.dirname(existing_artifact_path)),
                        target_path=existing_artifact_path,
                        extra={
                            "queue_reason": "agency_unresolved",
                            "saved_filename": os.path.basename(existing_artifact_path),
                        },
                    )
                manual_trace_text = lean_raw_value(row.get("tracelog", row.get("Tracelog", "")))
                manual_download_path_text = lean_raw_value(
                    row.get("file download", row.get("download_path", ""))
                )
                # Prevent accidental full re-downloads when legacy rows have empty tracelog/path.
                # Re-download is now treated as an explicit user action via delete_data checkbox.
                manual_redownload_requested = bool(
                    delete_requested or artifact_redownload_forced or pending_retry_force_redownload
                )
                if pending_retry_force_redownload:
                    row["tracelog"] = _trace_line(
                        "DOWNLOAD",
                        (
                            f"PENDING_RETRY_RESUME | reason={pending_entry_reason or 'pending_retry'} "
                            f"| queue={str((pending_entry or {}).get('queue_path', '') or _pending_resolution_queue_path(final_dir, year_tag))}"
                        ),
                        row.get("tracelog", ""),
                    )
                if (
                    not manual_redownload_requested
                    and (not bool(manual_trace_text.strip()))
                    and (not bool(manual_download_path_text.strip()))
                ):
                    logger.info(
                        "[ResumeGuard] ignored empty tracelog/download_path for processed_id=%s "
                        "(delete_data not checked).",
                        trid or row.get("Record_ID", ""),
                    )
                manual_file_missing_hold = "file_missing" in manual_trace_text.lower()
                if delete_requested:
                    deleted_targets = _purge_previous_download_artifacts(
                        row, final_dir, year_tag, document_folder
                    )
                    if deleted_targets:
                        row["tracelog"] = _trace_line(
                            "DOWNLOAD",
                            f"XoÃ¡ dá»¯ liá»‡u: Ä‘Ã£ dá»n {len(deleted_targets)} má»¥c file download cÅ©; giá»¯ nguyÃªn dÃ²ng Excel",
                            row.get("tracelog", ""),
                        )
                        notify_user(
                            f"[DeleteData] ÄÃ£ dá»n {len(deleted_targets)} má»¥c cÅ© cho {record_id}.",
                            "INFO",
                        )
                    else:
                        row["tracelog"] = _trace_line(
                            "DOWNLOAD",
                            "XoÃ¡ dá»¯ liá»‡u: khÃ´ng tÃ¬m tháº¥y file cÅ© Ä‘á»ƒ dá»n; giá»¯ nguyÃªn dÃ²ng Excel",
                            row.get("tracelog", ""),
                        )
                # ChÃ¡Â»â€˜ng download trÃƒÂ¹ng LÃ¡Â»â€ºp B: Excel flag
                flag = str(row.get("chon_tai_file", "")).strip().lower()
                if _is_runtime_skip_enabled(
                    "skip_download_when_user_unchecked", True
                ) and flag in ("??Â", "khong", "no", "0", "false"):
                    await _close_prefetched_detail_payload(prefetched_payload)
                    row["status"] = "Skipped (Excluded by user)"
                    row["tracelog"] = _trace_line(
                        "DOWNLOAD",
                        "BÃ¡Â»Â qua - ngÃ†Â°Ã¡Â»Âi dÃƒÂ¹ng check 'Ã¢ËœÂ' trong Excel",
                        row.get("tracelog", ""),
                    )
                    _sync_excel_row_fields(row)
                    all_task_data.append(row)
                    skip_count += 1
                    continue

                if manual_file_missing_hold and not manual_redownload_requested:
                    await _close_prefetched_detail_payload(prefetched_payload)
                    row["status"] = "Missing physical file"
                    if not existing_artifact_path:
                        row["download_path"] = ""
                    pending_queue_path = _queue_pending_retry_state(
                        final_dir,
                        year_tag,
                        row,
                        reason="missing_physical_file",
                        error_text="file_missing_hold",
                        target_path=document_folder,
                    )
                    row["tracelog"] = _trace_line(
                        "DOWNLOAD",
                        "THIEU FILE | FILE_MISSING_HOLD | user chua xoa tracelog/file download nen giu trang thai",
                        row.get("tracelog", ""),
                    )
                    row["tracelog"] = _trace_line(
                        "DOWNLOAD",
                        f"PENDING_RETRY | reason=missing_physical_file | queue={pending_queue_path}",
                        row.get("tracelog", ""),
                    )
                    _sync_excel_row_fields(row)
                    all_task_data.append(row)
                    skip_count += 1
                    continue

                if (
                    not delete_requested
                    and existing_artifact_path
                    and not manual_redownload_requested
                ):
                    await _close_prefetched_detail_payload(prefetched_payload)
                    removed_dupes = _cleanup_suffix_duplicates(document_folder, base)
                    row["download_path"] = row.get("download_path") or (
                        f'=HYPERLINK("{os.path.abspath(existing_artifact_path)}", "Mở File")'
                    )
                    row["status"] = "Skipped (Existing artifact detected)"
                    row["tracelog"] = _trace_line_with_file_path(
                        "DOWNLOAD",
                        "DU FILE | SKIP_EXISTING_OK | matched by so_den + so_ky_hieu",
                        row.get("tracelog", ""),
                        existing_artifact_path,
                        path_label="PATH",
                    )
                    if removed_dupes:
                        row["tracelog"] = _trace_line(
                            "DOWNLOAD",
                            f"CLEANUP | removed duplicate suffix files: {len(removed_dupes)}",
                            row.get("tracelog", ""),
                        )
                    if restored_from_pending_queue:
                        row["tracelog"] = _trace_line_with_file_path(
                            "DOWNLOAD",
                            f"RESTORE_PENDING_OK | {restored_pending_msg or 'restored pending artifact'}",
                            row.get("tracelog", ""),
                            existing_artifact_path,
                        )
                    if pending_resolution_required:
                        row["tracelog"] = _trace_line(
                            "DOWNLOAD",
                            f"PENDING_RESOLUTION | queue={pending_queue_path or _pending_resolution_queue_path(final_dir, year_tag)}",
                            row.get("tracelog", ""),
                        )
                    if trid:
                        processed_ids.add(trid)
                        state["processed_ids"] = list(processed_ids)
                    _sync_excel_row_fields(row)
                    all_task_data.append(row)
                    skip_count += 1
                    continue

                # ChÃ¡Â»â€˜ng download trÃƒÂ¹ng LÃ¡Â»â€ºp A: processed_ids set
                if (
                    _is_runtime_skip_enabled("skip_download_when_processed_id_exists", True)
                    and not delete_requested
                    and trid
                    and trid in processed_ids
                ):
                    if manual_redownload_requested:
                        if artifact_redownload_forced:
                            logger.info(
                                "[ResumeGuard] processed_id=%s bypass skip because existing artifact was quarantined (%s).",
                                trid,
                                artifact_reject_reason or "invalid_existing_artifact",
                            )
                        else:
                            logger.info(
                                "[ResumeGuard] processed_id=%s bypass skip because delete_data is checked.",
                                trid,
                            )
                    elif existing_artifact_path:
                        await _close_prefetched_detail_payload(prefetched_payload)
                        row["download_path"] = row.get("download_path") or (
                            f'=HYPERLINK("{os.path.abspath(existing_artifact_path)}", "Mở File")'
                        )
                        row["status"] = "Skipped (Already downloaded)"
                        row["tracelog"] = _trace_line_with_file_path(
                            "DOWNLOAD",
                            "DU FILE | SKIP_CACHE_OK | checkpoint says downloaded",
                            row.get("tracelog", ""),
                            existing_artifact_path,
                            path_label="PATH",
                        )
                        if restored_from_pending_queue:
                            row["tracelog"] = _trace_line_with_file_path(
                                "DOWNLOAD",
                                f"RESTORE_PENDING_OK | {restored_pending_msg or 'restored pending artifact'}",
                                row.get("tracelog", ""),
                                existing_artifact_path,
                            )
                        if pending_resolution_required:
                            row["tracelog"] = _trace_line(
                                "DOWNLOAD",
                                f"PENDING_RESOLUTION | queue={pending_queue_path or _pending_resolution_queue_path(final_dir, year_tag)}",
                                row.get("tracelog", ""),
                            )
                        _sync_excel_row_fields(row)
                        all_task_data.append(row)
                        skip_count += 1
                        continue
                    else:
                        await _close_prefetched_detail_payload(prefetched_payload)
                        row["status"] = "Missing physical file"
                        row["download_path"] = ""
                        pending_queue_path = _queue_pending_retry_state(
                            final_dir,
                            year_tag,
                            row,
                            reason="missing_physical_file",
                            error_text="checkpoint_missing_physical_file",
                            target_path=document_folder,
                        )
                        row["tracelog"] = _trace_line(
                            "DOWNLOAD",
                            "THIEU FILE | FILE_MISSING | checkpoint says downloaded | xoa tracelog hoac file download de tai lai",
                            row.get("tracelog", ""),
                        )
                        row["tracelog"] = _trace_line(
                            "DOWNLOAD",
                            f"PENDING_RETRY | reason=missing_physical_file | queue={pending_queue_path}",
                            row.get("tracelog", ""),
                        )
                        _sync_excel_row_fields(row)
                        all_task_data.append(row)
                        skip_count += 1
                        continue

                # Quy tÃ¡ÂºÂ¯c 3: ChÃ¡Â»â€˜ng download trÃƒÂ¹ng dÃ¡Â»Â±a trÃƒÂªn File cÃ…Â© Ã„â€˜ÃƒÂ£ tÃ¡ÂºÂ£i (Tracelog == Success)
                sig_dl = "|".join(
                    [
                        str(row.get("so_den", "")).strip().lower(),
                        symbol.strip().lower(),
                        str(row.get("trich_yeu_col", "")).strip().lower(),
                        agency.strip().lower(),
                    ]
                )
                sig_dl = _existing_excel_skip_signature(row) or sig_dl
                if (
                    _is_runtime_skip_enabled(
                        "skip_download_when_master_excel_marks_downloaded", True
                    )
                    and not delete_requested
                    and sig_dl in existing_sigs_downloaded
                ):
                    if manual_redownload_requested:
                        logger.info(
                            "[ResumeGuard] signature=%s bypass master-excel skip because delete_data is checked.",
                            sig_dl,
                        )
                    elif existing_artifact_path:
                        await _close_prefetched_detail_payload(prefetched_payload)
                        row["download_path"] = row.get("download_path") or (
                            f'=HYPERLINK("{os.path.abspath(existing_artifact_path)}", "Mở File")'
                        )
                        row["status"] = "Skipped (Already downloaded in Master Excel)"
                        row["tracelog"] = _trace_line_with_file_path(
                            "DOWNLOAD",
                            "DU FILE | SKIP_MASTER_OK | master excel says downloaded",
                            row.get("tracelog", ""),
                            existing_artifact_path,
                            path_label="PATH",
                        )
                        if restored_from_pending_queue:
                            row["tracelog"] = _trace_line_with_file_path(
                                "DOWNLOAD",
                                f"RESTORE_PENDING_OK | {restored_pending_msg or 'restored pending artifact'}",
                                row.get("tracelog", ""),
                                existing_artifact_path,
                            )
                        if pending_resolution_required:
                            row["tracelog"] = _trace_line(
                                "DOWNLOAD",
                                f"PENDING_RESOLUTION | queue={pending_queue_path or _pending_resolution_queue_path(final_dir, year_tag)}",
                                row.get("tracelog", ""),
                            )
                        _sync_excel_row_fields(row)
                        all_task_data.append(row)
                        skip_count += 1
                        continue
                    else:
                        await _close_prefetched_detail_payload(prefetched_payload)
                        row["status"] = "Missing physical file"
                        row["download_path"] = ""
                        pending_queue_path = _queue_pending_retry_state(
                            final_dir,
                            year_tag,
                            row,
                            reason="missing_physical_file",
                            error_text="master_excel_missing_physical_file",
                            target_path=document_folder,
                        )
                        row["tracelog"] = _trace_line(
                            "DOWNLOAD",
                            "THIEU FILE | FILE_MISSING | master excel says downloaded | xoa tracelog hoac file download de tai lai",
                            row.get("tracelog", ""),
                        )
                        row["tracelog"] = _trace_line(
                            "DOWNLOAD",
                            f"PENDING_RETRY | reason=missing_physical_file | queue={pending_queue_path}",
                            row.get("tracelog", ""),
                        )
                        _sync_excel_row_fields(row)
                        all_task_data.append(row)
                        skip_count += 1
                        continue

                notify_user(
                    f"[{absolute_idx}/{download_total_all}] {symbol} - {agency[:35]}...",
                    "INFO",
                )
                # Keep the canonical path plan computed above; do not rebuild it with raw agency text here.

                success = False
                tmp_path = None
                actual_err = ""
                doc_retry_cap = doc_retry_max_base
                effective_retry_cap = doc_retry_cap
                doc_process_timeout_s = max(
                    180.0,
                    min(float(dl_cfg.get("download_timeout", 300)) + 60.0, 240.0),
                )
                web_latency_now = _runtime_web_latency_snapshot()
                if float(web_latency_now.get("p75", 0.0) or 0.0) >= 3.5:
                    doc_retry_cap = min(6, max(doc_retry_cap, 4))
                    effective_retry_cap = doc_retry_cap
                for doc_attempt in range(1, doc_retry_cap + 1):
                    try:
                        success, tmp_path, actual_err = await asyncio.wait_for(
                            _process_document(
                                actual_page=actual_page,
                                data_frame=data_frame,
                                row=row,
                                download_dir=download_dir,
                                download_timeout=float(dl_cfg.get("download_timeout", 300)),
                                target_folder=document_folder,
                                target_base=base,
                                target_page=row.get("page_scraped"),
                                collector=behavior_bot,
                                portal_info=selected_portal,
                                prefetched_detail_payload=prefetched_payload,
                            ),
                            timeout=doc_process_timeout_s,
                        )
                    except asyncio.TimeoutError:
                        success = False
                        tmp_path = None
                        actual_err = (
                            "portal_inbox_recovery_failed: document processing timeout "
                            f"after {doc_process_timeout_s:.0f}s for symbol={symbol}"
                        )
                        logger.error(
                            "[DocWatchdog] timeout record=%s symbol=%s after %.0fs",
                            row.get("Record_ID", ""),
                            row.get("so_ky_hieu_col", ""),
                            doc_process_timeout_s,
                        )
                        break
                    if success:
                        if doc_attempt > 1:
                            logger.info(
                                "[DocRetry] success after retry record=%s symbol=%s attempt=%s/%s",
                                row.get("Record_ID", ""),
                                row.get("so_ky_hieu_col", ""),
                                doc_attempt,
                                doc_retry_cap,
                            )
                        break
                    err_text = str(actual_err or "")
                    retryable = _is_retryable_doc_error(err_text)
                    if retryable and _is_primary_popup_mismatch(err_text):
                        popup_retry_cap = 2
                        popup_latency = _runtime_web_latency_snapshot()
                        if float(popup_latency.get("p75", 0.0) or 0.0) >= 5.5:
                            popup_retry_cap = 1
                        popup_retry_cap = min(doc_retry_cap, max(1, popup_retry_cap))
                        if popup_retry_cap < effective_retry_cap:
                            effective_retry_cap = popup_retry_cap
                            logger.info(
                                "[DocRetryPolicy] primary popup mismatch => cap=%s/%s record=%s symbol=%s web_latency(avg=%.2fs,p75=%.2fs)",
                                effective_retry_cap,
                                doc_retry_cap,
                                row.get("Record_ID", ""),
                                row.get("so_ky_hieu_col", ""),
                                float(popup_latency.get("avg", 0.0) or 0.0),
                                float(popup_latency.get("p75", 0.0) or 0.0),
                            )
                    if doc_attempt >= effective_retry_cap or not retryable:
                        break
                    delay_s = _doc_retry_delay_s(doc_attempt)
                    latency = _runtime_web_latency_snapshot()
                    logger.warning(
                        "[DocRetry] record=%s symbol=%s attempt=%s/%s retry_in=%.2fs web_latency(avg=%.2fs,p75=%.2fs) err=%s",
                        row.get("Record_ID", ""),
                        row.get("so_ky_hieu_col", ""),
                        doc_attempt,
                        effective_retry_cap,
                        delay_s,
                        float(latency.get("avg", 0.0) or 0.0),
                        float(latency.get("p75", 0.0) or 0.0),
                        err_text[:300],
                    )
                    notify_user(
                        f"[Retry {doc_attempt}/{effective_retry_cap}] {row.get('so_ky_hieu_col','')} - doi {delay_s:.1f}s de tai lai.",
                        "WARNING",
                    )
                    await asyncio.sleep(delay_s)

                if actual_err and "browser/page Ã„â€˜ÃƒÂ£ Ã„â€˜ÃƒÂ³ng" in str(actual_err).lower():
                    browser_lost = True
                    state["last_stage"] = "BrowserClosed"
                    save_checkpoint(checkpoint_file, state)
                    notify_user(f"DÃ¡Â»Â«ng sÃ¡Â»â€ºm: {actual_err}", "ERROR")
                    _abort_run_on_error(str(actual_err), row)
                    break

                if success and tmp_path:
                    _, ext = os.path.splitext(tmp_path)
                    candidate_path = os.path.join(document_folder, f"{base}{ext}")
                    long_file_base = base

                    candidate_is_current_download = os.path.abspath(
                        candidate_path
                    ) == os.path.abspath(tmp_path)
                    if (
                        os.path.exists(candidate_path)
                        and not delete_requested
                        and not candidate_is_current_download
                    ):
                        try:
                            current_sha = _sha256_file(candidate_path)
                        except Exception:
                            current_sha = ""

                        if (
                            existing_manifest
                            and existing_manifest.get("signature") == signature
                            and existing_manifest.get("sha256") == current_sha
                        ):
                            try:
                                os.remove(tmp_path)
                            except Exception:
                                pass
                            row["status"] = "Success"
                            row["tracelog"] = _trace_line_with_file_path(
                                "DOWNLOAD",
                                f"TÃƒÂ¡i sÃ¡Â»Â­ dÃ¡Â»Â¥ng file Ã„â€˜ÃƒÂ£ tÃ¡Â»â€œn tÃ¡ÂºÂ¡i - {os.path.basename(candidate_path)}",
                                row.get("tracelog", ""),
                                candidate_path,
                            )
                            row["download_path"] = (
                                f'=HYPERLINK("{os.path.abspath(candidate_path)}", "MÃ¡Â»Å¸ File")'
                            )
                            try:
                                meta = json.loads(row.get("Bot_Metadata", "{}"))
                                meta["download_time"] = datetime.now().strftime(
                                    "%Y-%m-%d %H:%M:%S"
                                )
                                meta["saved_filename"] = os.path.basename(candidate_path)
                                meta["file_size_kb"] = round(
                                    os.path.getsize(candidate_path) / 1024, 1
                                )
                                meta["download_signature"] = signature
                                meta["restore_key"] = _download_restore_key(row)
                                meta["file_sha256"] = current_sha
                                meta["reused_existing_file"] = True
                                row["Bot_Metadata"] = json.dumps(meta, ensure_ascii=False)
                            except Exception:
                                pass
                            pending_queue_path = _sync_pending_resolution_state(
                                final_dir,
                                year_tag,
                                row,
                                pending_required=pending_resolution_required,
                                source_path=candidate_path,
                                manifest_path=_download_manifest_path(os.path.dirname(candidate_path)),
                                target_path=candidate_path,
                                extra={
                                    "queue_reason": "agency_unresolved",
                                    "saved_filename": os.path.basename(candidate_path),
                                },
                            )
                            if pending_resolution_required:
                                row["tracelog"] = _trace_line(
                                    "DOWNLOAD",
                                    f"PENDING_RESOLUTION | queue={pending_queue_path}",
                                    row.get("tracelog", ""),
                                )
                            if trid:
                                processed_ids.add(trid)
                                state["processed_ids"] = list(processed_ids)
                                state["last_success_record_id"] = row.get("Record_ID", "")
                                state["last_success_symbol"] = symbol
                                state["last_success_signature"] = signature
                                save_checkpoint(checkpoint_file, state)
                            _sync_excel_row_fields(row)
                            all_task_data.append(row)
                            notify_user(
                                f"REUSED: {os.path.basename(candidate_path)}",
                                "SUCCESS",
                            )
                            dl_count += 1
                            continue

                        quarantine_reason = "signature_mismatch"
                        if existing_manifest and existing_manifest.get("signature") == signature:
                            quarantine_reason = "checksum_mismatch"
                        quarantine_dir = _quarantine_folder(
                            final_dir,
                            year_tag,
                            quarantine_reason,
                            row,
                        )
                        quarantine_base = _compose_name(
                            os.path.basename(candidate_path),
                            row.get("Record_ID", ""),
                            max_len=120,
                        )
                        quarantine_path = _build_unique_path(quarantine_dir, quarantine_base, ext)
                        os.makedirs(quarantine_dir, exist_ok=True)
                        shutil.move(candidate_path, quarantine_path)
                        _write_quarantine_record(
                            quarantine_dir,
                            row,
                            quarantine_reason,
                            source_path=quarantine_path,
                            target_path=candidate_path,
                            extra={
                                "previous_manifest": existing_manifest,
                                "previous_sha256": current_sha,
                            },
                        )
                        await _wait_for_cloud_sync_stability(
                            [
                                quarantine_path,
                                _download_manifest_path(quarantine_dir),
                            ],
                            cloud_cfg,
                            delay_sec=cloud_download_delay,
                            label=f"quarantine {os.path.basename(quarantine_path)}",
                        )

                    if not delete_requested and _path_too_long(candidate_path):
                        compact_doc_folder_name, compact_file_base = _build_compact_document_name_parts(row, symbol)
                        compact_document_folder = os.path.join(year_folder, compact_doc_folder_name)
                        compact_long_file_base = _path_safe_file_base(compact_document_folder, long_file_base, ext)
                        compact_candidate_base = compact_long_file_base or compact_file_base
                        compact_candidate_path = os.path.join(compact_document_folder, f"{compact_candidate_base}{ext}")
                        if _path_too_long(compact_candidate_path):
                            compact_candidate_base = compact_file_base
                            compact_candidate_path = os.path.join(compact_document_folder, f"{compact_candidate_base}{ext}")
                        if not _path_too_long(compact_candidate_path):
                            logger.info(
                                "[PathBudget] switched to compact document folder record=%s symbol=%s len=%s->%s",
                                row.get("Record_ID", ""),
                                row.get("so_ky_hieu_col", ""),
                                len(os.path.abspath(candidate_path)),
                                len(os.path.abspath(compact_candidate_path)),
                            )
                            document_folder = compact_document_folder
                            manifest_path = _download_manifest_path(document_folder)
                            existing_manifest = _read_json_file(manifest_path)
                            base = compact_candidate_base
                            candidate_path = os.path.join(document_folder, f"{base}{ext}")

                    if delete_requested:
                        final_path = candidate_path
                    else:
                        safe_base = _path_safe_file_base(document_folder, base, ext)
                        if safe_base != base:
                            logger.info(
                                "[PathBudget] file base trimmed for safe path record=%s symbol=%s len=%s->%s",
                                row.get("Record_ID", ""),
                                row.get("so_ky_hieu_col", ""),
                                len(base),
                                len(safe_base),
                            )
                            base = safe_base
                        final_path = _build_unique_path(document_folder, base, ext)

                    if delete_requested and os.path.exists(final_path):
                        try:
                            if os.path.isdir(final_path):
                                shutil.rmtree(final_path)
                            else:
                                os.remove(final_path)
                        except Exception:
                            pass

                    if _path_too_long(final_path):
                        original_final_path = final_path
                        compact_base = _path_safe_file_base(document_folder, long_file_base, ext)
                        fallback_bases = [
                            compact_base,
                            _compose_name(
                                _safe_symbol_component(symbol, max_len=16),
                                row.get("so_den", ""),
                                _row_day_month(row, row.get("Record_ID", "")),
                                max_len=32,
                                sep="-",
                            ),
                            _safe_filename(row.get("so_den", ""), max_len=18) or "doc",
                            "doc",
                        ]
                        chosen_path = ""
                        chosen_base = base
                        for candidate_base in fallback_bases:
                            candidate_base = str(candidate_base or "").strip()
                            if not candidate_base:
                                continue
                            candidate_path = (
                                os.path.join(document_folder, f"{candidate_base}{ext}")
                                if delete_requested
                                else _build_unique_path(document_folder, candidate_base, ext)
                            )
                            if not _path_too_long(candidate_path):
                                chosen_path = candidate_path
                                chosen_base = candidate_base
                                break
                        if chosen_path:
                            logger.info(
                                "[PathBudget] kept folder fixed and trimmed file base record=%s symbol=%s len=%s -> %s",
                                row.get("Record_ID", ""),
                                row.get("so_ky_hieu_col", ""),
                                len(os.path.abspath(original_final_path)),
                                len(os.path.abspath(chosen_path)),
                            )
                            base = chosen_base
                            final_path = chosen_path

                    restored, restored_path, restored_msg = _restore_quarantine_candidate(
                        final_dir=final_dir,
                        year_tag=year_tag,
                        final_path=final_path,
                        signature=signature,
                        row=row,
                    )
                    if restored and restored_path:
                        try:
                            os.remove(tmp_path)
                        except Exception:
                            pass
                        row["status"] = "Success"
                        row["tracelog"] = _trace_line_with_file_path(
                            "DOWNLOAD",
                            f"Restore quarantine OK - {os.path.basename(restored_path)}",
                            row.get("tracelog", ""),
                            restored_path,
                        )
                        row["download_path"] = (
                            f'=HYPERLINK("{os.path.abspath(restored_path)}", "MÃ¡Â»Å¸ File")'
                        )
                        try:
                            meta = json.loads(row.get("Bot_Metadata", "{}"))
                            meta["download_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                            meta["saved_filename"] = os.path.basename(restored_path)
                            meta["file_size_kb"] = round(os.path.getsize(restored_path) / 1024, 1)
                            meta["download_signature"] = signature
                            meta["restore_key"] = _download_restore_key(row)
                            meta["file_sha256"] = _sha256_file(restored_path)
                            meta["restored_from_quarantine"] = True
                            row["Bot_Metadata"] = json.dumps(meta, ensure_ascii=False)
                        except Exception:
                            pass
                        pending_queue_path = _sync_pending_resolution_state(
                            final_dir,
                            year_tag,
                            row,
                            pending_required=pending_resolution_required,
                            source_path=restored_path,
                            manifest_path=_download_manifest_path(os.path.dirname(restored_path)),
                            target_path=restored_path,
                            extra={
                                "queue_reason": "agency_unresolved",
                                "saved_filename": os.path.basename(restored_path),
                            },
                        )
                        if pending_resolution_required:
                            row["tracelog"] = _trace_line(
                                "DOWNLOAD",
                                f"PENDING_RESOLUTION | queue={pending_queue_path}",
                                row.get("tracelog", ""),
                            )
                        if trid:
                            processed_ids.add(trid)
                            state["processed_ids"] = list(processed_ids)
                            state["last_success_record_id"] = row.get("Record_ID", "")
                            state["last_success_symbol"] = symbol
                            state["last_success_signature"] = signature
                            save_checkpoint(checkpoint_file, state)
                        _sync_excel_row_fields(row)
                        all_task_data.append(row)
                        notify_user(
                            f"RESTORED: {os.path.basename(restored_path)}",
                            "SUCCESS",
                        )
                        await _wait_for_cloud_sync_stability(
                            [
                                restored_path,
                                _download_manifest_path(os.path.dirname(restored_path)),
                            ],
                            cloud_cfg,
                            delay_sec=cloud_download_delay,
                            label=f"restore {os.path.basename(restored_path)}",
                        )
                        dl_count += 1
                        continue

                    if _path_too_long(final_path):
                        final_path_len = len(os.path.abspath(final_path))
                        quarantine_dir = _quarantine_folder(
                            final_dir, year_tag, "path_too_long", row
                        )
                        quarantine_base = _quarantine_file_base(row)
                        quarantine_path = _build_unique_path(quarantine_dir, quarantine_base, ext)
                        os.makedirs(quarantine_dir, exist_ok=True)
                        shutil.move(tmp_path, quarantine_path)
                        _write_quarantine_record(
                            quarantine_dir,
                            row,
                            "path_too_long",
                            source_path=quarantine_path,
                            target_path=final_path,
                            extra={
                                "suggested_filename": os.path.basename(quarantine_path),
                                "final_path_too_long": True,
                                "final_path_len": final_path_len,
                            },
                        )
                        await _wait_for_cloud_sync_stability(
                            [
                                quarantine_path,
                                _download_manifest_path(quarantine_dir),
                            ],
                            cloud_cfg,
                            delay_sec=cloud_download_delay,
                            label=f"quarantine {os.path.basename(quarantine_path)}",
                        )
                        row["status"] = "Quarantine (Path too long)"
                        row["tracelog"] = _trace_line_with_file_path(
                            "DOWNLOAD",
                            f"THIEU FILE | QUARANTINE path too long ({final_path_len} chars) - {os.path.basename(quarantine_path)}",
                            row.get("tracelog", ""),
                            quarantine_path,
                        )
                        row["download_path"] = (
                            f'=HYPERLINK("{os.path.abspath(quarantine_path)}", "MÃ¡Â»Å¸ File")'
                        )
                        try:
                            meta = json.loads(row.get("Bot_Metadata", "{}"))
                            meta["download_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                            meta["saved_filename"] = os.path.basename(quarantine_path)
                            meta["file_size_kb"] = round(
                                os.path.getsize(quarantine_path) / 1024, 1
                            )
                            meta["download_signature"] = signature
                            meta["restore_key"] = _download_restore_key(row)
                            meta["file_sha256"] = _sha256_file(quarantine_path)
                            meta["quarantine_reason"] = "path_too_long"
                            meta["final_path_len"] = final_path_len
                            row["Bot_Metadata"] = json.dumps(meta, ensure_ascii=False)
                        except Exception:
                            pass
                        _sync_excel_row_fields(row)
                        all_task_data.append(row)
                        notify_user(
                            f"QUARANTINE: {os.path.basename(quarantine_path)} ({final_path_len} chars)",
                            "WARNING",
                        )
                        err_count += 1
                        # Path-too-long is a per-file issue: quarantine + continue.
                        # Do not trigger global stop-all for this case.
                        logger.warning(
                            "[SkipContinue] path too long quarantined; continue run. record=%s symbol=%s path_len=%s",
                            row.get("Record_ID", ""),
                            row.get("so_ky_hieu", ""),
                            final_path_len,
                        )
                        continue

                    os.makedirs(document_folder, exist_ok=True)

                    source_path = _recover_missing_download_source(
                        tmp_path=tmp_path,
                        candidate_path=candidate_path,
                        final_path=final_path,
                        download_dir=download_dir,
                        document_folder=document_folder,
                        base=base,
                        ext=ext,
                    )
                    if not source_path:
                        existing_artifact_after_download = _find_existing_download_artifact(
                            row,
                            final_dir,
                            year_tag,
                            document_folder,
                            _read_json_file(manifest_path),
                            base,
                        )
                        if existing_artifact_after_download:
                            logger.warning(
                                "[MoveRecover] finalized using existing artifact path=%s record=%s symbol=%s",
                                existing_artifact_after_download,
                                row.get("Record_ID", ""),
                                row.get("so_ky_hieu_col", ""),
                            )
                            source_path = existing_artifact_after_download
                    if not source_path:
                        missing_move_msg = (
                            f"download source missing before final move | tmp={tmp_path} | final={final_path}"
                        )
                        logger.warning(
                            "[SkipContinue] %s | record=%s symbol=%s",
                            missing_move_msg,
                            row.get("Record_ID", ""),
                            row.get("so_ky_hieu_col", ""),
                        )
                        row["status"] = "Missing source after download"
                        row["download_path"] = ""
                        row["tracelog"] = _trace_line(
                            "DOWNLOAD",
                            f"THIEU FILE | RETRY_NEXT_RUN | {missing_move_msg}",
                            row.get("tracelog", ""),
                        )
                        pending_queue_path = _queue_pending_retry_state(
                            final_dir,
                            year_tag,
                            row,
                            reason="missing_source_after_download",
                            error_text=missing_move_msg,
                            target_path=final_path,
                            extra={
                                "saved_filename": os.path.basename(final_path),
                            },
                        )
                        row["tracelog"] = _trace_line(
                            "DOWNLOAD",
                            f"PENDING_RETRY | reason=missing_source_after_download | queue={pending_queue_path}",
                            row.get("tracelog", ""),
                        )
                        try:
                            meta = json.loads(row.get("Bot_Metadata", "{}"))
                            meta["last_error"] = missing_move_msg
                            meta["error_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                            meta["download_signature"] = signature
                            meta["restore_key"] = _download_restore_key(row)
                            row["Bot_Metadata"] = json.dumps(meta, ensure_ascii=False)
                        except Exception:
                            pass
                        _sync_excel_row_fields(row)
                        all_task_data.append(row)
                        notify_user(
                            f"SKIP: missing source after download event - {row.get('so_ky_hieu_col', '')}",
                            "WARNING",
                        )
                        err_count += 1
                        actual_err = missing_move_msg
                        continue

                    if os.path.abspath(source_path) != os.path.abspath(final_path):
                        # ThÃ¡Â»Â­ move file nhiÃ¡Â»Âu lÃ¡ÂºÂ§n Ã„â€˜Ã¡Â»Æ’ trÃƒÂ¡nh lÃ¡Â»â€”i Antivirus lock file tÃ¡ÂºÂ¡m thÃ¡Â»Âi
                        moved_ok = False
                        last_move_error: Exception | None = None
                        for _ in range(5):
                            try:
                                shutil.move(source_path, final_path)
                                moved_ok = True
                                break
                            except PermissionError as exc:
                                last_move_error = exc
                                time.sleep(0.5)
                            except FileNotFoundError as exc:
                                last_move_error = exc
                                recovered_source = _recover_missing_download_source(
                                    tmp_path=source_path,
                                    candidate_path=candidate_path,
                                    final_path=final_path,
                                    download_dir=download_dir,
                                    document_folder=document_folder,
                                    base=base,
                                    ext=ext,
                                )
                                if not recovered_source or os.path.abspath(recovered_source) == os.path.abspath(source_path):
                                    break
                                logger.warning(
                                    "[MoveRecover] source path rotated %s -> %s",
                                    source_path,
                                    recovered_source,
                                )
                                source_path = recovered_source
                                time.sleep(0.3)
                        if not moved_ok:
                            if os.path.exists(final_path):
                                logger.info(
                                    "[MoveRecover] final path already present after move retries: %s",
                                    final_path,
                                )
                            elif last_move_error is not None:
                                raise last_move_error
                            else:
                                shutil.move(
                                    source_path, final_path
                                )  # LÃ¡ÂºÂ§n cuÃ¡Â»â€˜i, nÃ¡ÂºÂ¿u lÃ¡Â»â€”i thÃƒÂ¬ vÃ„Æ’ng exception luÃƒÂ´n
                    removed_dupes = _cleanup_suffix_duplicates(document_folder, base)

                    post_reject_reason, post_reject_detail = _existing_artifact_reject_reason(
                        row=row,
                        final_dir=final_dir,
                        year_tag=year_tag,
                        candidate_path=final_path,
                        manifest_data=None,
                    )
                    if post_reject_reason:
                        quarantine_dir = _quarantine_folder(
                            final_dir,
                            year_tag,
                            post_reject_reason,
                            row,
                        )
                        quarantine_base = _compose_name(
                            os.path.basename(final_path),
                            row.get("Record_ID", ""),
                            max_len=120,
                        )
                        quarantine_path = _build_unique_path(
                            quarantine_dir,
                            quarantine_base,
                            ext,
                        )
                        os.makedirs(quarantine_dir, exist_ok=True)
                        shutil.move(final_path, quarantine_path)
                        try:
                            if os.path.exists(manifest_path):
                                os.remove(manifest_path)
                        except Exception:
                            pass
                        _write_quarantine_record(
                            quarantine_dir,
                            row,
                            post_reject_reason,
                            source_path=quarantine_path,
                            target_path=final_path,
                            extra={
                                "validation_detail": post_reject_detail,
                                "stage": "post_download_identity_guard",
                            },
                        )
                        await _wait_for_cloud_sync_stability(
                            [
                                quarantine_path,
                                _download_manifest_path(quarantine_dir),
                            ],
                            cloud_cfg,
                            delay_sec=cloud_download_delay,
                            label=f"quarantine post-guard {os.path.basename(quarantine_path)}",
                        )
                        post_guard_err = (
                            "Popup mismatch: downloaded artifact content identity mismatch "
                            f"(reason={post_reject_reason})"
                        )
                        row["status"] = "Quarantine (Post-download identity mismatch)"
                        row["tracelog"] = _trace_line_with_file_path(
                            "DOWNLOAD",
                            f"QUARANTINE post-download guard | reason={post_reject_reason}",
                            row.get("tracelog", ""),
                            quarantine_path,
                        )
                        pending_queue_path = _queue_pending_retry_state(
                            final_dir,
                            year_tag,
                            row,
                            reason="popup_mismatch",
                            error_text=post_guard_err,
                            manifest_path=_download_manifest_path(quarantine_dir),
                            target_path=document_folder,
                            extra={
                                "validation_reason": post_reject_reason,
                                "saved_filename": os.path.basename(quarantine_path),
                            },
                        )
                        row["tracelog"] = _trace_line(
                            "DOWNLOAD",
                            f"PENDING_RETRY | reason=popup_mismatch | queue={pending_queue_path}",
                            row.get("tracelog", ""),
                        )
                        _merge_row_bot_metadata(
                            row,
                            quarantine_reason=post_reject_reason,
                            error=post_guard_err,
                            record_id=row.get("Record_ID", ""),
                            signature=signature,
                            restore_key=_download_restore_key(row),
                            created_at=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        )
                        state["last_error"] = post_guard_err
                        state["last_error_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        save_checkpoint(checkpoint_file, state)
                        _sync_excel_row_fields(row)
                        all_task_data.append(row)
                        logger.warning(
                            "[PostDownloadGuard] quarantined record=%s symbol=%s reason=%s path=%s",
                            row.get("Record_ID", ""),
                            row.get("so_ky_hieu_col", ""),
                            post_reject_reason,
                            quarantine_path,
                        )
                        notify_user(
                            f"QUARANTINE: post-download identity mismatch - {os.path.basename(quarantine_path)}",
                            "WARNING",
                        )
                        err_count += 1
                        continue

                    row["status"] = "Success"
                    row["tracelog"] = _trace_line_with_file_path(
                        "DOWNLOAD",
                        f"DU FILE | Tai OK - {os.path.basename(final_path)} ({round(os.path.getsize(final_path) / 1024, 1)} KB)",
                        row.get("tracelog", ""),
                        final_path,
                    )
                    if removed_dupes:
                        row["tracelog"] = _trace_line(
                            "DOWNLOAD",
                            f"CLEANUP | removed duplicate suffix files: {len(removed_dupes)}",
                            row.get("tracelog", ""),
                        )
                    # Excel expects "download_path" dictionary key to populate "Ã„ÂÃ†Â°Ã¡Â»Âng dÃ¡ÂºÂ«n file lÃ†Â°u"
                    row["download_path"] = (
                        f'=HYPERLINK("{os.path.abspath(final_path)}", "Má»Ÿ File")'
                    )

                    # CÃ¡ÂºÂ­p nhÃ¡ÂºÂ­t processed_ids sau mÃ¡Â»â€”i file thÃƒÂ nh cÃƒÂ´ng
                    if trid:
                        processed_ids.add(trid)
                        state["processed_ids"] = list(processed_ids)
                        state["last_success_record_id"] = row.get("Record_ID", "")
                        state["last_success_symbol"] = symbol
                        state["last_success_signature"] = signature
                        state["last_error"] = ""
                        save_checkpoint(checkpoint_file, state)

                    try:
                        # CÃ¡ÂºÂ­p nhÃ¡ÂºÂ­t JSON Metadata Ã„â€˜Ã¡Â»Æ’ cÃƒÂ¡c lÃ¡ÂºÂ§n chÃ¡ÂºÂ¡y sau biÃ¡ÂºÂ¿t chÃƒÂ­nh xÃƒÂ¡c Ã„â€˜ÃƒÂ£ tÃ¡ÂºÂ£i path nÃƒÂ o
                        meta = json.loads(row.get("Bot_Metadata", "{}"))
                        meta["download_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        meta["saved_filename"] = os.path.basename(final_path)
                        meta["file_size_kb"] = round(os.path.getsize(final_path) / 1024, 1)
                        meta["download_signature"] = signature
                        meta["restore_key"] = _download_restore_key(row)
                        meta["file_sha256"] = _sha256_file(final_path)
                        row["Bot_Metadata"] = json.dumps(meta, ensure_ascii=False)
                        manifest_path = _download_manifest_path(os.path.dirname(final_path))
                        _write_json_file(
                            manifest_path,
                            {
                                "signature": signature,
                                "restore_key": _download_restore_key(row),
                                "saved_filename": os.path.basename(final_path),
                                "file_path": os.path.abspath(final_path),
                                "file_sha256": meta["file_sha256"],
                                "file_size_kb": meta["file_size_kb"],
                                "download_mode": row.get("download_mode", ""),
                                "attachment_count": row.get("attachment_count", 0),
                                "bundle_saved_filename": row.get("bundle_saved_filename", ""),
                                "bundle_file_path": row.get("bundle_download_path", ""),
                                "record_id": row.get("Record_ID", ""),
                                "so_den": row.get("so_den", ""),
                                "so_ky_hieu": row.get("so_ky_hieu_col", ""),
                                "trich_yeu": row.get("trich_yeu_col", ""),
                                "agency": _manifest_agency_name(row),
                                "popup_guard_status": meta.get("popup_guard_status", ""),
                                "popup_guard_message": meta.get("popup_guard_message", ""),
                                "popup_guard_hits": meta.get("popup_guard_hits", {}),
                                "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            },
                        )
                        pending_queue_path = _sync_pending_resolution_state(
                            final_dir,
                            year_tag,
                            row,
                            pending_required=pending_resolution_required,
                            source_path=final_path,
                            manifest_path=manifest_path,
                            target_path=final_path,
                            extra={
                                "queue_reason": "agency_unresolved",
                                "saved_filename": os.path.basename(final_path),
                            },
                        )
                        if pending_resolution_required:
                            row["tracelog"] = _trace_line(
                                "DOWNLOAD",
                                f"PENDING_RESOLUTION | queue={pending_queue_path}",
                                row.get("tracelog", ""),
                            )
                        await _wait_for_cloud_sync_stability(
                            [final_path, manifest_path],
                            cloud_cfg,
                            delay_sec=cloud_download_delay,
                            label=f"download {os.path.basename(final_path)}",
                        )
                    except Exception:
                        pass

                    notify_user(
                        f"OK: {os.path.basename(final_path)}"
                        f" ({os.path.getsize(final_path) / 1024:.1f} KB)",
                        "SUCCESS",
                    )
                    dl_count += 1
                    new_portal_download_failure_streak = 0
                else:
                    if actual_err and "popup mismatch" in str(actual_err).lower():
                        quarantine_dir = _quarantine_folder(
                            final_dir, year_tag, "popup_mismatch", row
                        )
                        _write_quarantine_record(
                            quarantine_dir,
                            row,
                            "popup_mismatch",
                            extra={"error": str(actual_err)},
                        )
                        await _wait_for_cloud_sync_stability(
                            _download_manifest_path(quarantine_dir),
                            cloud_cfg,
                            delay_sec=cloud_download_delay,
                            label=f"quarantine popup mismatch {row.get('Record_ID', '')}",
                        )
                        row["status"] = "Quarantine (Popup mismatch)"
                        row["tracelog"] = _trace_line(
                            "DOWNLOAD",
                            f"QUARANTINE popup mismatch - {actual_err}",
                            row.get("tracelog", ""),
                        )
                        pending_queue_path = _queue_pending_retry_state(
                            final_dir,
                            year_tag,
                            row,
                            reason="popup_mismatch",
                            error_text=actual_err,
                            manifest_path=_download_manifest_path(quarantine_dir),
                            target_path=document_folder,
                        )
                        row["tracelog"] = _trace_line(
                            "DOWNLOAD",
                            f"PENDING_RETRY | reason=popup_mismatch | queue={pending_queue_path}",
                            row.get("tracelog", ""),
                        )
                        _merge_row_bot_metadata(
                            row,
                            quarantine_reason="popup_mismatch",
                            error=str(actual_err),
                            record_id=row.get("Record_ID", ""),
                            signature=signature,
                            restore_key=_download_restore_key(row),
                            created_at=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        )
                        _sync_excel_row_fields(row)
                        all_task_data.append(row)
                        notify_user(f"QUARANTINE: popup mismatch - {actual_err}", "WARNING")
                        err_count += 1
                        # Keep popup-mismatch as quarantine+skip so the run can continue.
                        continue

                    row["status"] = "Failed"
                    row["tracelog"] = _trace_line(
                        "DOWNLOAD",
                        f"Lá»—i tải - {actual_err} | RETRY_NEXT_RUN",
                        row.get("tracelog", ""),
                    )
                    pending_retry_reason = _pending_retry_reason_from_error(actual_err)
                    pending_queue_path = _queue_pending_retry_state(
                        final_dir,
                        year_tag,
                        row,
                        reason=pending_retry_reason,
                        error_text=actual_err,
                        target_path=document_folder,
                    )
                    row["tracelog"] = _trace_line(
                        "DOWNLOAD",
                        f"PENDING_RETRY | reason={pending_retry_reason} | queue={pending_queue_path}",
                        row.get("tracelog", ""),
                    )

                    try:
                        meta = json.loads(row.get("Bot_Metadata", "{}"))
                        meta["last_error"] = str(actual_err)
                        meta["error_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        row["Bot_Metadata"] = json.dumps(meta, ensure_ascii=False)
                    except Exception:
                        pass

                    notify_user(f"Lá»—i: {actual_err}", "WARNING")
                    err_count += 1
                    state["last_error"] = str(actual_err)
                    state["last_error_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    save_checkpoint(checkpoint_file, state)
                    if _is_critical_portal_state_error(actual_err):
                        _abort_run_on_error(str(actual_err), row)
                    if _is_systemic_download_error(actual_err, row):
                        systemic_download_failure_streak += 1
                        logger.warning(
                            "[DownloadGuard] systemic failure streak=%s/%s record=%s symbol=%s error=%s",
                            systemic_download_failure_streak,
                            systemic_download_failure_limit,
                            row.get("Record_ID", ""),
                            row.get("so_ky_hieu_col", ""),
                            str(actual_err),
                        )
                    else:
                        systemic_download_failure_streak = 0
                    # Per-file download/fuzzy-find errors should be retried in next run
                    # and must not stop the entire batch.
                    logger.warning(
                        "[SkipContinue] per-file error; continue run. record=%s symbol=%s error=%s",
                        row.get("Record_ID", ""),
                        row.get("so_ky_hieu", ""),
                        str(actual_err),
                    )

                _sync_excel_row_fields(row)
                all_task_data.append(row)
                if systemic_download_failure_streak >= systemic_download_failure_limit:
                    retry_stage = _classify_retry_stage(str(actual_err), "TransientError")
                    state["last_stage"] = retry_stage
                    state["last_error"] = (
                        f"[DownloadGuard] systemic failure streak={systemic_download_failure_streak}/"
                        f"{systemic_download_failure_limit} record={row.get('Record_ID', '')} "
                        f"symbol={row.get('so_ky_hieu_col', '')} err={actual_err}"
                    )
                    state["last_error_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    save_checkpoint(checkpoint_file, state)
                    notify_user(
                        (
                            "[PortalRetry] Portal/session co dau hieu roi hoặc load khong on dinh. "
                            "Bot se tu dang nhap lai va resume tu checkpoint."
                            if retry_stage == "NetworkDisconnected"
                            else "[DownloadGuard] Phat hien chuoi loi he thong khi resolve/download. "
                            "Bot se retry lai toan task tu checkpoint."
                        ),
                        "ERROR",
                    )
                    logger.error(
                        "[DownloadGuard] escalate to %s after %s systemic failures; last_err=%s",
                        retry_stage,
                        systemic_download_failure_streak,
                        actual_err,
                    )
                    raise RuntimeError(
                        "Repeated systemic download/row-resolve failures detected; escalate to self-heal retry."
                    )
                if portal_strategy == "new_portal":
                    normalized_err = str(actual_err or "").lower()
                    if any(
                        marker in normalized_err
                        for marker in (
                            "no new-portal attachment",
                            "archive download blocked",
                            "bundle fallback disabled",
                            "could not find the download button",
                            "browser did not emit a download",
                        )
                    ):
                        new_portal_download_failure_streak += 1
                    else:
                        new_portal_download_failure_streak = 0
                    if (
                        new_portal_download_failure_limit > 0
                        and new_portal_download_failure_streak >= new_portal_download_failure_limit
                    ):
                        notify_user(
                            f"[NewPortalGuard] Dừng sớm sau {new_portal_download_failure_streak} lỗi download giống nhau để tránh mất thời gian.",
                            "WARNING",
                        )
                        logger.warning(
                            "[NewPortalGuard] stop early after %s repeated failures; last_err=%s",
                            new_portal_download_failure_streak,
                            actual_err,
                        )
                        new_portal_download_failure_streak = 0

            for leftover_payload in list(parallel_prefetch_cache.values()):
                await _close_prefetched_detail_payload(leftover_payload)
            parallel_prefetch_cache.clear()

            # Ã¢â€â‚¬Ã¢â€â‚¬ [9] EXPORT EXCEL KÃ¡ÂºÂ¾T QUÃ¡ÂºÂ¢ CUÃ¡Â»ÂI (QUÃƒÂ TRÃƒÅ’NH KÃ¡ÂºÂ¾T THÃƒÅ¡C) Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬Ã¢â€â‚¬
            state["last_stage"] = "Done" if not browser_lost else "BrowserClosed"
            save_checkpoint(checkpoint_file, state)
            final_export_rows = _merge_export_rows_with_latest_results(
                final_rows_full, all_task_data
            )
            mode_rows_final = {
                1: list(final_export_rows),
                2: list(final_export_rows),
                3: list(final_export_rows),
            }
            logger.info(
                "[FinalExport] base_rows=%s updated_rows=%s merged_rows=%s",
                len(final_rows_full),
                len(all_task_data),
                len(final_export_rows),
            )
            await export_to_excel_with_filters(
                final_export_rows,
                task_output_dir,
                excel_filename,
                _EXCEL_COLUMNS,
                preserve_missing_active_rows=not portal_surface_scan_complete,
            )
            await _wait_for_cloud_sync_stability(
                excel_path,
                cloud_cfg,
                delay_sec=cloud_excel_delay,
                label=f"final excel export {excel_filename}",
            )
            popup_guard_audit_path = _write_popup_guard_audit(final_export_rows, excel_path)
            if popup_guard_audit_path:
                await _wait_for_cloud_sync_stability(
                    popup_guard_audit_path,
                    cloud_cfg,
                    delay_sec=cloud_excel_delay,
                    label=f"final audit export {os.path.basename(popup_guard_audit_path)}",
                )
            mode_export_paths.update(
                await _export_extra_mode_files(
                    selected_modes=selected_modes,
                    primary_mode=primary_mode,
                    mode5_date_scope=mode5_date_scope,
                    mode_rows=mode_rows_final,
                    base_excel_name=base_excel_name,
                    task_output_dir=task_output_dir,
                    cloud_cfg=cloud_cfg,
                    cloud_excel_delay=cloud_excel_delay,
                    stage_label="final",
                    preferred_paths=mode_export_paths,
                )
            )
            msg_done = f"Hoan tat! Tai OK: {dl_count} | Loi: {err_count} | Skip: {skip_count}."
            popup_title = "Hoan tat nhiem vu | Task completed"
            popup_error = False
            if browser_lost:
                msg_done = f"Dung som do browser/page da dong. {msg_done}"
                popup_title = "Dung som nhiem vu | Task stopped early"
                popup_error = True
            session_status = "browser_closed" if browser_lost else "done"
            session_detail = msg_done
            try:
                handled_count = int(dl_count + err_count + skip_count)
                update_status_context(
                    stage="BrowserClosed" if browser_lost else "Done",
                    current=handled_count,
                    total=len(download_rows),
                    summary=msg_done,
                    detail=f"Task finished. {msg_done}",
                    level="WARNING" if popup_error else "SUCCESS",
                    extras={
                        "ok_count": int(dl_count),
                        "error_count": int(err_count),
                        "skip_count": int(skip_count),
                        "download_handled_count": handled_count,
                        "last_result": "Task stopped early" if browser_lost else "Task completed",
                        "last_issue": msg_done if browser_lost else "",
                        "record_id": "",
                        "symbol": "",
                    },
                )
            except Exception:
                pass
            notify_user(msg_done, "WARNING" if popup_error else "SUCCESS")
            _disable_progress_monitor_relaunch()
            _show_popup(
                popup_title,
                f"Task finished.\n\n{msg_done}\n\nBot will auto-exit cleanly.",
                is_error=popup_error,
                wait=False,
            )
            return excel_path, task_output_dir

        except (_GracefulStopRequested, STCSoftStopRequested) as e:
            session_status = "stopped"
            session_detail = str(e)
            try:
                update_status_context(
                    stage="StopRequested",
                    summary="Da dung mem va luu checkpoint | Soft stop saved",
                    detail=f"Task stopped safely: {e}",
                    level="WARNING",
                    extras={"last_issue": str(e)},
                )
            except Exception:
                pass
            notify_user(
                f"Dung mem thanh cong | Soft stop saved: {e}. Lan sau co the resume tiep.",
                "WARNING",
            )
            _disable_progress_monitor_relaunch()
            _show_popup(
                "Dung mem va luu checkpoint | Soft stop saved",
                f"Bot da dung mem va luu checkpoint an toan.\n\n{str(e)}\n\n"
                "Lan sau ban co the resume tiep tu checkpoint.\n\n"
                "[English] Bot stopped safely and saved a checkpoint for resume.",
                is_error=False,
                wait=False,
            )
            return excel_path, task_output_dir
        except _HardStopAllError as e:
            session_status = "fatal_stop"
            session_detail = str(e)
            try:
                update_status_context(
                    stage="FatalError",
                    summary=f"STOP ALL: {e}",
                    detail=f"Critical stop detected: {e}",
                    level="ERROR",
                    extras={"last_issue": str(e)},
                )
            except Exception:
                pass
            notify_user(f"STOP ALL kich hoat | Stop-all triggered: {e}", "ERROR")
            logger.error("[FailFast] Hard stop requested: %s", e)
            _disable_progress_monitor_relaunch()
            _show_popup(
                "Dung khan cap | Emergency stop",
                f"Da phat hien loi va da dung toan bo task ngay lap tuc:\n\n{str(e)}\n\n"
                "Vui long kiem tra log truoc khi chay lai.\n\n"
                "[English] A critical error was detected and the bot stopped all tasks immediately.",
                is_error=True,
            )
            return None, None
        except Exception as e:
            session_status = "error"
            session_detail = str(e)
            retry_stage = _classify_retry_stage(str(e), "")
            if not retry_stage:
                # DownloadGuard may raise a generic RuntimeError after it already
                # persisted a retriable checkpoint stage. Reuse that stage so
                # entrypoint self-heal can restart from checkpoint instead of hard stop.
                err_soft = _normalize_soft_compare(str(e))
                if "repeated systemic download row resolve failures detected" in err_soft:
                    persisted_stage = str(state.get("last_stage", "") or "").strip()
                    if persisted_stage in {"BrowserClosed", "NetworkDisconnected", "TransientError"}:
                        retry_stage = persisted_stage
                    else:
                        retry_stage = "TransientError"
            try:
                if retry_stage:
                    update_status_context(
                        stage=retry_stage,
                        summary=f"Retryable portal/session issue: {e}",
                        detail=f"Retryable exception: {e}",
                        level="WARNING",
                        extras={"last_issue": str(e)},
                    )
                else:
                    update_status_context(
                        stage="FatalError",
                        summary=f"System crash: {e}",
                        detail=f"Unhandled exception: {e}",
                        level="ERROR",
                        extras={"last_issue": str(e)},
                    )
            except Exception:
                pass
            if retry_stage:
                try:
                    state["last_stage"] = retry_stage
                    state["last_error"] = str(e)
                    state["last_error_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    save_checkpoint(checkpoint_file, state)
                except Exception:
                    pass
                if retry_stage == "NetworkDisconnected":
                    notify_user(
                        "[PortalRetry] Portal load/session bi gian doan. Bot se retry dang nhap lai toi da 3 lan.",
                        "WARNING",
                    )
                logger.warning("[MainTask] Retriable exception routed to self-heal: %s", e)
                return None, None
            notify_user(f"Crash he thong | System crash: {e}", "ERROR")
            logger.exception("[MainTask] Unhandled exception")
            _disable_progress_monitor_relaunch()
            _show_popup(
                "Loi crash nghiem trong | Critical crash",
                f"Bot da gap loi nghiem trong va bi dung:\n\n{str(e)}\n\n"
                "Vui long xem log de biet them chi tiet.\n\n"
                "[English] Bot hit a critical error and stopped. Please check logs for details.",
                is_error=True,
            )
            return None, None
        finally:
            try:
                if behavior_bot is not None:
                    behavior_bot.finish(status=session_status, detail=session_detail)
                    builtins.behavior_collector = behavior_bot
            except Exception:
                pass
            try:
                _write_runtime_handoff(
                    script_dir=script_dir,
                    checkpoint_file=checkpoint_file,
                    state=state if "state" in locals() else {},
                    session_status=session_status,
                    session_detail=session_detail,
                    portal_info=selected_portal if "selected_portal" in locals() else {},
                    excel_path=excel_path,
                    output_dir=task_output_dir,
                    task_log_path=task_log_path,
                    dl_count=dl_count,
                    err_count=err_count,
                    skip_count=skip_count,
                )
            except Exception:
                pass
            try:
                _detach_run_log_file(task_log_handler)
            except Exception:
                pass
            try:
                if "context" in locals() and "storage_state_path" in locals():
                    await context.storage_state(path=storage_state_path)
                    logger.info("[Session] Saved browser storage_state: %s", storage_state_path)
            except Exception as exc:
                logger.warning("[Session] KhÃ´ng lÆ°u Ä‘Æ°á»£c browser storage_state: %s", exc)
            try:
                await context.close()
                await browser.close()
            except Exception:
                pass
            try:
                _stop_passive_browser_guard()
            except Exception:
                pass
            _cleanup_owned_child_processes("run_daily_task_vb")


# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â
# SECTION 8 Ã¢â‚¬â€ ENTRYPOINT
# Ã¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢ÂÃ¢â€¢Â

if __name__ == "__main__":
    script_path = os.path.abspath(__file__)
    _script_dir, work_dir, parent_dir = _layout_dirs()
    task_runner_lock_path = _acquire_task_runner_lock(work_dir)

    # Self-check Ruff + Black khi chÃ¡ÂºÂ¡y trÃ¡Â»Â±c tiÃ¡ÂºÂ¿p
    # ThÃƒÂªm --fix flag Ã„â€˜Ã¡Â»Æ’ Ruff tÃ¡Â»Â± sÃ¡Â»Â­a: python daily_task_vb.py --fix
    if os.environ.get("STC_SKIP_SELF_CHECK", "").strip().lower() in {"1", "true", "yes", "on"}:
        logger.info("[SelfCheck] skipped by STC_SKIP_SELF_CHECK=1")
    else:
        _self_check(auto_fix="--fix" in sys.argv)

    logger.info("[Session] Start pid=%s script=%s args=%s", os.getpid(), script_path, sys.argv)

    # Clean up state nÃ¡ÂºÂ¿u cÃƒÂ³ cÃ¡Â»Â --reset
    if "--reset" in sys.argv:
        notify_user(
            "[Reset] Äang xÃ³a toÃ n bá»™ dá»¯ liá»‡u táº¡m vÃ  checkpoint Ä‘á»ƒ cháº¡y láº¡i tá»« Ä‘áº§u...",
            "INFO",
        )
        config = load_config()
        dl_cfg = config.get("download_manager", {})
        if not isinstance(dl_cfg, dict):
            dl_cfg = {}
        excel_cfg = config.get("excel_export", {})
        if not isinstance(excel_cfg, dict):
            excel_cfg = {}
        script_dir = _script_dir
        checkpoint_candidates = [
            _resolve_task_path(
                dl_cfg.get("checkpoint_file"),
                script_dir,
                os.path.join(script_dir, "checkpoint.json"),
            ),
            _resolve_task_path(
                dl_cfg.get("checkpoint_file"),
                work_dir,
                os.path.join(work_dir, "checkpoint.json"),
            ),
        ]
        checkpoint_candidates = [path for path in dict.fromkeys(checkpoint_candidates) if path]

        legacy_chk_file = _resolve_task_path(
            None,
            script_dir,
            os.path.join(script_dir, "checkpoint_vb.json"),
        )
        if (
            legacy_chk_file
            and legacy_chk_file not in checkpoint_candidates
            and _safe_remove_file(legacy_chk_file)
        ):
            if os.path.exists(legacy_chk_file):
                notify_user(f"WARNING: KhÃ´ng xÃ³a Ä‘Æ°á»£c {legacy_chk_file}", "WARNING")
            else:
                notify_user(f"ÄÃ£ xÃ³a {legacy_chk_file}", "INFO")

        saved_output_root = get_global_output_path(parent_dir)
        storage_root = _resolve_output_root_path(
            runtime_output_root="",
            saved_output_root=saved_output_root,
            download_cfg=dl_cfg,
            excel_cfg=excel_cfg,
            work_dir=work_dir,
        )
        download_dir_raw = dl_cfg.get("download_dir")
        download_dir = _resolve_task_path(
            download_dir_raw,
            work_dir,
            os.path.join(script_dir, ".tmp", "downloads"),
        )
        excel_dir_raw = (
            dl_cfg.get("excel_dir") or excel_cfg.get("excel_dir") or excel_cfg.get("output_dir")
        )
        if _is_legacy_placeholder_path(
            excel_dir_raw,
            {".", "./", ".\\", "./output", ".\\output", "output"},
        ):
            excel_dir_raw = None
        # Reset pháº£i dá»n cÃ¹ng root layout, khÃ´ng theo override cÅ©.
        excel_dir = storage_root
        task_log_dir = storage_root

        cleanup_targets = [
            storage_root,
            download_dir,
            excel_dir,
            task_log_dir,
            os.path.join(work_dir, "downloads"),
            os.path.join(work_dir, "output"),
            os.path.join(script_dir, "downloads"),
            os.path.join(script_dir, "output"),
            os.path.join(script_dir, ".tmp", "downloads"),
        ]
        for target in [item for item in dict.fromkeys(cleanup_targets) if item]:
            if _safe_remove_tree(target):
                notify_user(f"ÄÃ£ xÃ³a thÆ° má»¥c {target}", "INFO")
            else:
                notify_user(
                    f"WARNING: ÄÃ£ dá»n pháº§n lá»›n thÆ° má»¥c {target}, cÃ²n má»¥c bá»‹ khÃ³a sáº½ Ä‘á»ƒ láº¡i.",
                    "WARNING",
                )

        # 1. XÃƒÂ³a checkpoint
        generated_files = []
        for base_dir in dict.fromkeys([script_dir, work_dir]):
            generated_files.extend(
                [
                    os.path.join(base_dir, "adaptive_timing.json"),
                    os.path.join(base_dir, "behavior_telemetry.json"),
                    os.path.join(base_dir, "behavior_events.csv"),
                    os.path.join(base_dir, "performance_metrics.csv"),
                    os.path.join(base_dir, "crash_log.txt"),
                ]
            )
        generated_files.append(os.path.join(parent_dir, "global_output_path.txt"))
        for generated_file in generated_files:
            if _safe_remove_file(generated_file):
                if os.path.exists(generated_file):
                    notify_user(f"WARNING: KhÃ´ng xÃ³a Ä‘Æ°á»£c {generated_file}", "WARNING")
                else:
                    notify_user(f"ÄÃ£ xÃ³a {generated_file}", "INFO")

        for chk_file in checkpoint_candidates:
            if _safe_remove_file(chk_file):
                if os.path.exists(chk_file):
                    notify_user(f"WARNING: KhÃ´ng xÃ³a Ä‘Æ°á»£c {chk_file}", "WARNING")
                else:
                    notify_user(f"ÄÃ£ xÃ³a {chk_file}", "INFO")

            chk_stem, chk_ext = os.path.splitext(chk_file)
            for variant_chk in glob.glob(f"{chk_stem}_*{chk_ext}"):
                if _safe_remove_file(variant_chk):
                    if os.path.exists(variant_chk):
                        notify_user(f"WARNING: KhÃ´ng xÃ³a Ä‘Æ°á»£c {variant_chk}", "WARNING")
                    else:
                        notify_user(f"ÄÃ£ xÃ³a {variant_chk}", "INFO")

        # 2. XÃƒÂ³a thÃ†Â° mÃ¡Â»Â¥c downloads tÃ¡ÂºÂ¡m
        dl_dir = storage_root
        if _safe_remove_tree(dl_dir):
            notify_user(f"ÄÃ£ xÃ³a thÆ° má»¥c {dl_dir}", "INFO")
        else:
            notify_user(
                f"WARNING: ÄÃ£ dá»n pháº§n lá»›n thÆ° má»¥c {dl_dir}, cÃ²n má»¥c bá»‹ khÃ³a sáº½ Ä‘á»ƒ láº¡i.",
                "WARNING",
            )

        # 3. XÃƒÂ³a cÃƒÂ¡c file Excel cÃ…Â© trong output
        task_output_dir = storage_root
        if os.path.exists(task_output_dir):
            for f in glob.glob(os.path.join(task_output_dir, _excel_discovery_glob())):
                try:
                    os.remove(f)
                    notify_user(f"ÄÃ£ xÃ³a {os.path.basename(f)}", "INFO")
                except Exception as e:
                    notify_user(f"Lá»—i khi xÃ³a {f}: {e}", "WARNING")

        notify_user(
            "[Reset] HoÃ n táº¥t. Vui lÃ²ng cháº¡y láº¡i script bÃ¬nh thÆ°á»ng.", "SUCCESS"
        )
        sys.exit(0)

    # Detached/headless production must never show desktop toast UI by default.
    # Set STC_STATUS_NOTIFY=1 and STC_ALLOW_DETACHED_TOASTS=1 only for manual UI tests.
    if "--detached" in sys.argv:
        os.environ.setdefault("STC_STATUS_NOTIFY", "0")

    # Detached mode is now opt-in only (explicit --detached or STC_AUTO_DETACHED=1).
    # Default run stays in foreground to avoid long uncontrolled background execution.
    if "--detached" not in sys.argv and _runtime_auto_detached(default=False):
        script_path = os.path.abspath(__file__)
        work_dir = os.path.dirname(script_path)
        crash_log = os.path.join(work_dir, "crash_log.txt")
        child_args = [arg for arg in sys.argv[1:] if arg != "--detached"]
        if "--auto-output-default" not in child_args:
            child_args.append("--auto-output-default")
        child_cmd = [_resolve_real_python_executable(), script_path, "--detached", *child_args]
        creationflags = subprocess.CREATE_NEW_CONSOLE if os.name == "nt" else 0
        crash_handle = open(crash_log, "a", encoding="utf-8", buffering=1)
        child_env = os.environ.copy()
        child_env["STC_STATUS_NOTIFY"] = "0"
        try:
            subprocess.Popen(
                child_cmd,
                cwd=work_dir,
                stdin=subprocess.DEVNULL,
                stdout=crash_handle,
                stderr=subprocess.STDOUT,
                env=child_env,
                creationflags=creationflags,
                close_fds=False if os.name == "nt" else True,
            )
            logger.info("[Launcher] Spawned detached child pid in separate console.")
        finally:
            crash_handle.close()
        sys.exit(0)
    if "--detached" not in sys.argv:
        logger.info("[Launcher] Foreground mode (no auto-detach).")

    config_for_prompt = load_config()
    if not isinstance(config_for_prompt, dict):
        config_for_prompt = {}
    prompt_download_cfg = config_for_prompt.get("download_manager", {})
    if not isinstance(prompt_download_cfg, dict):
        prompt_download_cfg = {}
    prompt_excel_cfg = config_for_prompt.get("excel_export", {})
    if not isinstance(prompt_excel_cfg, dict):
        prompt_excel_cfg = {}
    runtime_output_root = str(
        os.environ.get("STC_OUTPUT_ROOT_CHOICE", "")
        or getattr(builtins, "stc_output_root_choice", "")
        or ""
    ).strip()
    default_output_root = _resolve_output_root_path(
        runtime_output_root=runtime_output_root,
        saved_output_root=get_global_output_path(parent_dir),
        download_cfg=prompt_download_cfg,
        excel_cfg=prompt_excel_cfg,
        work_dir=work_dir,
    )
    auto_output_default = (
        ((("--detached" in sys.argv) and _popup_mode() not in {"interactive", "passive"}))
        or "--auto-output-default" in sys.argv
        or os.environ.get("STC_AUTO_OUTPUT_DEFAULT", "").strip().lower()
        in {"1", "true", "yes", "y"}
    )
    if auto_output_default:
        builtins.stc_output_root_choice = default_output_root
        logger.info("[OutputRoot] Auto-accepted default output root: %s", default_output_root)
    else:
        builtins.stc_output_root_choice = _prompt_output_root_choice(
            default_output_root, timeout_s=10
        )

    # Disable the in-process Tk progress widget by default.
    # It creates Tk windows on a background thread, which can trigger
    # Tcl_AsyncDelete / broken-pipe crashes while Playwright is running.
    progress_widget_enabled = (
        os.environ.get("STC_ENABLE_PROGRESS_WIDGET", "").strip().lower()
        in {"1", "true", "yes", "on"}
    )
    widget = None
    if progress_widget_enabled:
        try:
            widget = STCMiniProgress(title="STC Bot")
            logger.info("[Progress] STCMiniProgress enabled by env flag.")
        except Exception as exc:
            widget = None
            logger.warning("[Progress] Cannot start STCMiniProgress, using headless mode: %s", exc)
    else:
        logger.info("[Progress] STCMiniProgress disabled_for_stability (set STC_ENABLE_PROGRESS_WIDGET=1 to enable).")

    class _WidgetAdapter:
        """Adapter: chuyÃ¡Â»Æ’n lÃ¡Â»â€¡nh update tÃ¡Â»Â« run_daily_task_vb sang STCMiniProgress API."""

        def update(self, **kw):
            if widget is None:
                return
            metrics = kw.get("metrics") or kw.get("status") or kw.get("detail") or ""
            mode = kw.get("progress_mode", "indeterminate")
            level = kw.get("level", "INFO")
            if mode == "determinate":
                widget.update(kw.get("progress_val", 0), kw.get("progress_max", 100), text=metrics)
            else:
                widget.indeterminate(text=metrics)
            if kw.get("status"):
                widget.set_status(kw["status"], level=level)
            if kw.get("detail") and kw.get("detail") != kw.get("status"):
                widget.log(kw["detail"], level=level)

        def log(self, text, level: str = "INFO"):
            if widget is None:
                return
            widget.log(text, level=level)

        def set_status(self, text, level: str = "INFO"):
            if widget is None:
                return
            widget.set_status(text, level=level)

        def set_metrics(self, text):
            if widget is None:
                return
            widget.set_metrics(text)

        def indeterminate(self, text=None):
            if widget is None:
                return
            widget.indeterminate(text=text)

        def close(self):
            if widget is None:
                return
            widget.close()

    builtins.widget_instance = _WidgetAdapter()

    try:
        heal_cfg = config_for_prompt.get("self_healing", {})
        if not isinstance(heal_cfg, dict):
            heal_cfg = {}
        max_restarts = min(3, max(0, int(heal_cfg.get("max_browser_restarts", 3) or 3)))
        restart_delay = float(heal_cfg.get("restart_delay_sec", 30) or 30)
        stop_all_on_error = _runtime_stop_all_on_error(default=True)
        logger.info("[Entrypoint] stop_all_on_error=%s", stop_all_on_error)
        excel_result = None
        out_dir = None
        chk_cfg = load_config().get("download_manager", {})
        if not isinstance(chk_cfg, dict):
            chk_cfg = {}
        chk_file = _resolve_task_path(
            chk_cfg.get("checkpoint_file"),
            work_dir,
            os.path.join(work_dir, "checkpoint.json"),
        )
        bootstrap_task_log_path = os.path.join(work_dir, "logs", "task_runtime.log")
        try:
            update_status_context(
                stage="Task",
                summary="Khoi dong task moi | Starting new task",
                detail="Dang khoi tao runner, progress monitor va checkpoint. | Initializing runner, progress monitor, and checkpoint.",
                level="INFO",
                extras={
                    "record_id": "",
                    "symbol": "",
                    "last_result": "Starting",
                    "last_output": "",
                    "last_issue": "",
                },
            )
        except Exception:
            pass
        if _should_launch_progress_monitor():
            _launch_progress_monitor_if_needed(
                work_dir,
                chk_file,
                bootstrap_task_log_path,
                force=True,
            )
        else:
            _stop_progress_monitor_now(work_dir, label="bootstrap-disabled")

        def _active_checkpoint_file() -> str:
            runtime = getattr(builtins, "stc_progress_monitor_runtime", None) or {}
            runtime_checkpoint = str(runtime.get("checkpoint_file", "") or "").strip()
            if runtime_checkpoint:
                return runtime_checkpoint
            return chk_file

        def _mark_terminal_stop(detail: str, stage: str = "FatalError") -> None:
            try:
                state = load_checkpoint(_active_checkpoint_file())
                state["last_stage"] = stage
                state["last_error"] = detail
                state["last_error_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                save_checkpoint(_active_checkpoint_file(), state)
            except Exception as exc:
                logger.warning("[Entrypoint] Could not mark terminal stop: %s", exc)

        retriable_stages = {"BrowserClosed", "NetworkDisconnected", "TransientError"}
        for attempt in range(1, max_restarts + 2):
            if attempt > 1:
                prev_stage = str(load_checkpoint(_active_checkpoint_file()).get("last_stage", "") or "")
                if prev_stage == "NetworkDisconnected":
                    msg = (
                        f"Portal re-login retry {attempt - 1}/{max_restarts}: "
                        f"wait {restart_delay:.0f}s, then resume from checkpoint."
                    )
                else:
                    msg = (
                        f"Self-healing restart {attempt - 1}/{max_restarts}: "
                        f"resume from checkpoint after {restart_delay:.0f}s."
                    )
                logger.warning("[SelfHeal] %s", msg)
                update_widget(msg)
                time.sleep(restart_delay)

            logger.info("[Entrypoint] attempt=%s/%s begin", attempt, max_restarts + 1)
            excel_result, out_dir = asyncio.run(run_daily_task_vb())

            chk_state = load_checkpoint(_active_checkpoint_file())
            last_stage = str(chk_state.get("last_stage", ""))
            should_retry = last_stage in retriable_stages
            logger.info(
                "[Entrypoint] attempt=%s finished excel_result=%s out_dir=%s last_stage=%s should_retry=%s",
                attempt,
                bool(excel_result),
                bool(out_dir),
                last_stage,
                should_retry,
            )
            if last_stage == "FatalError":
                logger.error(
                    "[Entrypoint][FailFast] fatal stage detected, skip self-heal retry (last_stage=%s).",
                    last_stage,
                )
                break
            if excel_result is not None:
                break
            if should_retry:
                if attempt > max_restarts:
                    if last_stage == "NetworkDisconnected":
                        detail = (
                            f"Portal re-login exhausted after {max_restarts} retry(s); "
                            f"last_stage={last_stage or 'unknown'}."
                        )
                        logger.error(
                            "[PortalRetry] Max re-login attempts reached; last_stage=%s",
                            last_stage,
                        )
                    else:
                        detail = (
                            f"Self-healing exhausted after {max_restarts} restart(s); "
                            f"last_stage={last_stage or 'unknown'}."
                        )
                        logger.error("[SelfHeal] Max restart attempts reached; last_stage=%s", last_stage)
                    _mark_terminal_stop(detail)
                    notify_user(
                        (
                            "[PortalRetry] Da thu dang nhap lai portal 3 lan nhung van roi. Bot dung task."
                            if last_stage == "NetworkDisconnected"
                            else "[SelfHeal] Da het so lan retry. Bot dung han de tranh treo/loop vo han."
                        ),
                        "ERROR",
                    )
                    break
                logger.warning(
                    "[SelfHeal] Will retry after retriable stage=%s (excel_result missing).",
                    last_stage,
                )
                continue
            if stop_all_on_error and excel_result is None:
                detail = (
                    f"Stop-all active and task ended without result; "
                    f"last_stage={last_stage or 'unknown'}."
                )
                logger.error(
                    "[Entrypoint][FailFast] stop-all active, skip self-heal retry (last_stage=%s).",
                    last_stage,
                )
                _mark_terminal_stop(detail)
                notify_user(
                    "[FailFast] Task dung han vi stop-all dang bat va phien nay ket thuc khong co ket qua.",
                    "ERROR",
                )
                break
            if not should_retry:
                break

        if out_dir:
            logger.info("[Entrypoint] Output folder ready: %s", out_dir)
        time.sleep(1)
    except Exception:
        logger.exception("[Entrypoint] Crash")
    finally:
        try:
            widget.close()
        except Exception:
            pass
        try:
            _stop_progress_monitor_now(work_dir, label="entrypoint")
        except Exception:
            pass
        try:
            _release_task_runner_lock(task_runner_lock_path)
        except Exception:
            pass
        try:
            logging.shutdown()
        except Exception:
            pass
        _cleanup_owned_child_processes("entrypoint")
        os._exit(0)






