# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import os
import queue
import re
import shutil
import socket
import subprocess
import threading
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from tkinter import BooleanVar, IntVar, StringVar, Tk, filedialog, messagebox
import tkinter as tk
from tkinter import scrolledtext


ROOT = Path(__file__).resolve().parent
LOCAL_RUNTIME_ROOT = Path(
    os.environ.get(
        "STC_LOCAL_RUNTIME_ROOT",
        str(Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "STC_AI_RUNTIME" / "task_daily_vb_di"),
    )
).expanduser()
CONFIG_PATH = ROOT / "config.json"
CHECKPOINT_PATH = ROOT / "checkpoint_vb_di.json"
LOG_PATH = ROOT / "logs" / "task_runtime.log"
PROCESSED_ROOT = ROOT / "processed"
DOCS_DIR = ROOT / "docs"
RUN_LOCK_PATH = ROOT / "runtime" / "main_flow.lock.json"
RUN_LOCK_STALE_SEC = 180
VENV_PYTHON = LOCAL_RUNTIME_ROOT / ".venv" / "Scripts" / "python.exe"
SCRAPER_SCRIPT = ROOT / "daily_task_vb_di.py"
SETUP_BAT = ROOT / "TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat"
MANUAL_BACKUP_ROOT = ROOT / "backup" / "VAN_BAN_DI" / "manual_snapshots"

PHASES = [
    {"id": "can_xu_ly", "code": "1", "title": "VÄƒn báº£n Ä‘i cáº§n xá»­ lÃ½", "subtitle": "Need action", "color": "#0F766E", "hotkey": "Ctrl+1"},
    {"id": "da_xu_ly", "code": "2", "title": "VÄƒn báº£n Ä‘i Ä‘Ã£ xá»­ lÃ½", "subtitle": "Processed", "color": "#7C3AED", "hotkey": "Ctrl+2"},
    {"id": "can_phat_hanh", "code": "3", "title": "VÄƒn báº£n Ä‘i Ä‘Ã£ phÃ¡t hÃ nh", "subtitle": "Issued", "color": "#B45309", "hotkey": "Ctrl+3"},
]
PHASE_BY_ID = {phase["id"]: phase for phase in PHASES}

BG = "#0B1220"
SURFACE = "#111827"
SURFACE_2 = "#172033"
PANEL = "#0F172A"
INK = "#E5EEF9"
MUTED = "#93A4BF"
ACCENT = "#38BDF8"
SUCCESS = "#22C55E"
WARN = "#F59E0B"
ERROR = "#EF4444"
IDLE = "#64748B"


@dataclass
class TaskHandle:
    task_id: str
    title: str
    process: subprocess.Popen[str] | None = None
    stop_requested: bool = False
    widget_log: scrolledtext.ScrolledText | None = None
    widget_status: tk.Label | None = None
    widget_meta: tk.Label | None = None
    widget_open: tk.Button | None = None
    status: str = "QUEUED"
    color: str = IDLE
    lines: list[str] = field(default_factory=list)


def mask_value(raw: str) -> str:
    value = str(raw or "").strip()
    if not value:
        return "-"
    if len(value) <= 3:
        return "*" * len(value)
    return value[:2] + "*" * max(2, len(value) - 4) + value[-2:]


def read_json(path: Path) -> dict:
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}


def latest_excel_file() -> Path | None:
    if not PROCESSED_ROOT.exists():
        return None
    files = sorted(PROCESSED_ROOT.rglob("*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)
    return files[0] if files else None


def latest_probe_file() -> Path | None:
    probe_root = ROOT / ".tmp"
    if not probe_root.exists():
        return None
    files = sorted(probe_root.rglob("*.json"), key=lambda p: p.stat().st_mtime, reverse=True)
    return files[0] if files else None


def read_run_lock() -> dict:
    return read_json(RUN_LOCK_PATH)


def is_run_lock_active(payload: dict) -> bool:
    if not isinstance(payload, dict):
        return False
    if str(payload.get("status", "")).strip().lower() != "running":
        return False
    try:
        heartbeat = float(payload.get("last_heartbeat_ts"))
    except Exception:
        return False
    return (datetime.now().timestamp() - heartbeat) <= RUN_LOCK_STALE_SEC


def delete_old_excels() -> int:
    count = 0
    if not PROCESSED_ROOT.exists():
        return count
    for phase_dir in PROCESSED_ROOT.glob("VBDI_*"):
        for file_path in phase_dir.glob("*.xlsx"):
            try:
                file_path.unlink()
                count += 1
            except Exception:
                pass
    return count


def open_path(path: Path) -> None:
    if not path.exists():
        messagebox.showwarning("Open path | Má»Ÿ thÆ° má»¥c", f"KhÃ´ng tÃ¬m tháº¥y | Not found:\n{path}")
        return
    os.startfile(str(path))


def normalize_backup_content(raw: str) -> str:
    text = str(raw or "").strip().lower()
    text = re.sub(r"\s+", "-", text)
    text = re.sub(r"[^a-z0-9._-]+", "-", text)
    text = re.sub(r"-{2,}", "-", text).strip("-._")
    return text or "manual-backup"


def build_manual_backup_name(content: str) -> str:
    stamp = datetime.now().strftime("%d.%m.%y")
    time_part = datetime.now().strftime("%I.%M.%p")
    return f"{stamp}.{normalize_backup_content(content)}.{time_part}"


def copy_if_exists(src: Path, dst: Path) -> None:
    if not src.exists():
        return
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dst)


def create_manual_snapshot(content: str) -> Path:
    snapshot_dir = MANUAL_BACKUP_ROOT / build_manual_backup_name(content)
    excel_dir = snapshot_dir / "excel"
    scrape_dir = snapshot_dir / "scrape_state"
    excel_dir.mkdir(parents=True, exist_ok=True)
    scrape_dir.mkdir(parents=True, exist_ok=True)

    if PROCESSED_ROOT.exists():
        for excel_file in PROCESSED_ROOT.rglob("*.xlsx"):
            try:
                relative = excel_file.relative_to(PROCESSED_ROOT)
            except Exception:
                relative = Path(excel_file.name)
            copy_if_exists(excel_file, excel_dir / relative)

    for src in [
        SCRAPER_SCRIPT,
        ROOT / "vb_di_control_center.py",
        CONFIG_PATH,
        CHECKPOINT_PATH,
        LOG_PATH,
        ROOT / "TASK_DAILY_VB_DI - CONTROL CENTER.08.06.26.bat",
        ROOT / "TASK_DAILY_VB_DI - CLASSIC RUN.08.06.26.bat",
        ROOT / "TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat",
        ROOT / "portable_setup.py",
    ]:
        copy_if_exists(src, scrape_dir / src.name)

    manifest = {
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "name": snapshot_dir.name,
        "content": content,
        "excel_root": str(excel_dir),
        "scrape_state_root": str(scrape_dir),
    }
    (snapshot_dir / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return snapshot_dir


class StatusPill(tk.Frame):
    def __init__(self, master: tk.Misc, label: str, color: str) -> None:
        super().__init__(master, bg=color, padx=10, pady=6)
        self._label = tk.Label(self, text=label, bg=color, fg="#FFFFFF", font=("Segoe UI", 9, "bold"))
        self._label.pack()

    def set(self, label: str, color: str) -> None:
        self.configure(bg=color)
        self._label.configure(text=label, bg=color)


class ControlCenter(Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("STC VB Di Control Center | Trung tÃ¢m Ä‘iá»u khiá»ƒn")
        self.geometry("480x540")
        self.minsize(420, 460)
        self.configure(bg=BG)

        self.event_queue: queue.Queue[tuple[str, str, str]] = queue.Queue()
        self.clock_text = StringVar(value="")
        self.header_text = StringVar(value="Ready to spawn tasks | Sáºµn sÃ ng táº¡o task")
        self.delete_old_var = BooleanVar(value=True)
        self.prepare_before_run_var = BooleanVar(value=True)
        self.reset_before_run_var = BooleanVar(value=False)
        self.phase_c_days_var = IntVar(value=self._default_phase_c_days())
        self.backup_content_var = StringVar(value="manual")
        self.base_excel_var = StringVar(value=self._default_base_excel())
        self.probe_phase_var = StringVar(value=PHASES[0]["id"])
        self.phase_vars = {phase["id"]: BooleanVar(value=True) for phase in PHASES}
        self.phase_count_labels: dict[str, tk.Label] = {}
        self.phase_card_frames: dict[str, tk.Frame] = {}
        self.phase_spawn_buttons: dict[str, tk.Button] = {}
        self.quick_stat_labels: dict[str, tk.Label] = {}
        self.tasks: dict[str, TaskHandle] = {}
        self.task_counter = 0
        self.active_tasks = 0
        self.task_lane_body: tk.Frame | None = None
        self.task_lane_count = StringVar(value="0 tasks | 0 tÃ¡c vá»¥")
        self.app_state = StatusPill(self, "IDLE", SUCCESS)
        self.main_flow_state = StatusPill(self, "CAN START", SUCCESS)
        self.main_flow_text = StringVar(value="Can start main flow now | CÃ³ thá»ƒ khá»Ÿi cháº¡y")
        self.page_host: tk.Frame | None = None
        self.scroll_canvas: tk.Canvas | None = None
        self.run_selected_btn: tk.Button | None = None
        self.run_all_btn: tk.Button | None = None

        self._build_ui()
        self._bind_hotkeys()
        self._refresh_status_cards()
        self._pump_events()
        self._tick_clock()

    def _default_phase_c_days(self) -> int:
        cfg = read_json(CONFIG_PATH)
        try:
            return int(cfg.get("scrape", {}).get("date_scope_days", 15))
        except Exception:
            return 15

    def _default_base_excel(self) -> str:
        cfg = read_json(CONFIG_PATH)
        configured = str(cfg.get("scrape", {}).get("base_excel_path", "") or "").strip()
        if configured and os.path.exists(configured):
            return configured
        latest = latest_excel_file()
        return str(latest) if latest else ""

    def _bind_hotkeys(self) -> None:
        self.bind("<F5>", lambda _e: self.run_selected())
        self.bind("<Control-Key-1>", lambda _e: self.run_phase("can_xu_ly"))
        self.bind("<Control-Key-2>", lambda _e: self.run_phase("da_xu_ly"))
        self.bind("<Control-Key-3>", lambda _e: self.run_phase("can_phat_hanh"))

    def _bind_mousewheel(self, canvas: tk.Canvas) -> None:
        def _scroll(delta: int) -> None:
            canvas.yview_scroll(int(-1 * (delta / 120)), "units")

        self.bind_all("<MouseWheel>", lambda e: _scroll(e.delta))
        self.bind_all("<Button-4>", lambda _e: canvas.yview_scroll(-1, "units"))
        self.bind_all("<Button-5>", lambda _e: canvas.yview_scroll(1, "units"))

    def _card(self, master: tk.Misc, title: str, color: str) -> tuple[tk.Frame, tk.Frame]:
        outer = tk.Frame(master, bg=color, bd=0, highlightthickness=0)
        inner = tk.Frame(outer, bg=SURFACE, padx=14, pady=14)
        inner.pack(fill="both", expand=True, padx=2, pady=2)
        tk.Label(inner, text=title, bg=SURFACE, fg=INK, font=("Segoe UI", 12, "bold"), anchor="w").pack(fill="x")
        return outer, inner

    def _build_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)

        shell = tk.Frame(self, bg=BG)
        shell.grid(row=0, column=0, sticky="nsew")
        shell.grid_columnconfigure(0, weight=1)
        shell.grid_rowconfigure(0, weight=1)

        canvas = tk.Canvas(shell, bg=BG, highlightthickness=0, bd=0)
        scroll = tk.Scrollbar(shell, orient="vertical", command=canvas.yview)
        host = tk.Frame(canvas, bg=BG)
        host.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        window_id = canvas.create_window((0, 0), window=host, anchor="nw")
        canvas.configure(yscrollcommand=scroll.set)
        canvas.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")
        shell.bind("<Configure>", lambda e: canvas.itemconfigure(window_id, width=e.width - scroll.winfo_width()))

        self.page_host = host
        self.scroll_canvas = canvas
        self._bind_mousewheel(canvas)

        self._build_header()
        self._build_run_board()
        self._build_control_board()
        self._build_status_board()
        self._build_task_board()

    def _build_header(self) -> None:
        assert self.page_host is not None
        bar = tk.Frame(self.page_host, bg=SURFACE_2, padx=14, pady=12)
        bar.pack(fill="x", padx=10, pady=(10, 8))
        bar.grid_columnconfigure(0, weight=1)
        tk.Label(bar, text="STC VB Äi Control Center", bg=SURFACE_2, fg=INK, font=("Segoe UI", 15, "bold")).grid(row=0, column=0, sticky="w")
        tk.Label(bar, text="Multi-lane | Song song", bg=SURFACE_2, fg=MUTED, font=("Segoe UI", 9)).grid(row=1, column=0, sticky="w", pady=(2, 0))
        tk.Label(bar, textvariable=self.header_text, bg=SURFACE_2, fg=MUTED, font=("Segoe UI", 8)).grid(row=2, column=0, sticky="w", pady=(2, 0))

        right = tk.Frame(bar, bg=SURFACE_2)
        right.grid(row=0, column=1, rowspan=3, sticky="e")
        self.app_state = StatusPill(right, "IDLE", SUCCESS)
        self.app_state.pack(side="left", padx=(0, 10))
        self.main_flow_state = StatusPill(right, "CAN START", SUCCESS)
        self.main_flow_state.pack(side="left", padx=(0, 10))
        tk.Label(right, textvariable=self.clock_text, bg=SURFACE_2, fg=INK, font=("Consolas", 11, "bold")).pack(side="left")
        tk.Label(bar, textvariable=self.main_flow_text, bg=SURFACE_2, fg=MUTED, font=("Segoe UI", 8)).grid(row=3, column=0, sticky="w", pady=(2, 0))

    def _build_run_board(self) -> None:
        assert self.page_host is not None
        outer, inner = self._card(self.page_host, "Run Flows | Luá»“ng cháº¡y", "#2563EB")
        outer.pack(fill="x", padx=10, pady=(0, 8))
        inner.grid_columnconfigure(0, weight=1)

        row = tk.Frame(inner, bg=SURFACE)
        row.pack(fill="x", pady=(12, 10))
        self.run_selected_btn = self._action_button(row, "Spawn Selected | Cháº¡y chá»n", ACCENT, self.run_selected, width=20)
        self.run_selected_btn.pack(side="left", padx=(0, 6))
        self.run_all_btn = self._action_button(row, "All", "#2563EB", self.run_all, width=8)
        self.run_all_btn.pack(side="left", padx=(0, 6))
        self._action_button(row, "Stop All", ERROR, self.stop_all_tasks, width=10).pack(side="left")

        for phase in PHASES:
            card = tk.Frame(inner, bg=phase["color"], padx=2, pady=2)
            card.pack(fill="x", pady=7)
            body = tk.Frame(card, bg=SURFACE_2, padx=14, pady=14)
            body.pack(fill="both", expand=True)
            self.phase_card_frames[phase["id"]] = body
            body.grid_columnconfigure(1, weight=1)
            tk.Checkbutton(
                body, text=phase["code"], variable=self.phase_vars[phase["id"]],
                bg=SURFACE_2, fg="#FFFFFF", activebackground=SURFACE_2, activeforeground="#FFFFFF",
                selectcolor=phase["color"], font=("Segoe UI", 14, "bold"), bd=0, highlightthickness=0
            ).grid(row=0, column=0, rowspan=2, sticky="nw", padx=(0, 12))
            tk.Label(body, text=f"{phase['title']} | {phase['subtitle']}", bg=SURFACE_2, fg=INK, font=("Segoe UI", 10, "bold"), anchor="w", wraplength=240, justify="left").grid(row=0, column=1, sticky="w")
            tk.Label(body, text=phase["hotkey"], bg=SURFACE_2, fg=MUTED, font=("Segoe UI", 8), anchor="w").grid(row=1, column=1, sticky="w", pady=(3, 0))
            stat_row = tk.Frame(body, bg=SURFACE_2)
            stat_row.grid(row=0, column=2, rowspan=2, sticky="e")
            count_label = tk.Label(stat_row, text="0 rows", bg=SURFACE_2, fg="#FFFFFF", font=("Consolas", 10, "bold"))
            count_label.pack(anchor="e")
            self.phase_count_labels[phase["id"]] = count_label
            spawn_btn = self._action_button(stat_row, "Spawn", phase["color"], lambda pid=phase["id"]: self.run_phase(pid), width=8)
            spawn_btn.pack(anchor="e", pady=(6, 0))
            self.phase_spawn_buttons[phase["id"]] = spawn_btn

    def _build_control_board(self) -> None:
        assert self.page_host is not None
        outer, inner = self._card(self.page_host, "Options | TÃ¹y chá»n", "#16A34A")
        outer.pack(fill="x", padx=10, pady=(0, 8))
        self._toggle_row(inner, "Delete old Excel | XÃ³a Excel cÅ©", self.delete_old_var, accent=SUCCESS).pack(fill="x", pady=(12, 8))
        self._toggle_row(inner, "Prepare env | Chuáº©n bá»‹ mÃ´i trÆ°á»ng", self.prepare_before_run_var, accent="#0EA5E9").pack(fill="x", pady=8)
        self._toggle_row(inner, "Reset checkpoint | Äáº·t láº¡i checkpoint", self.reset_before_run_var, accent=WARN).pack(fill="x", pady=8)
        days_row = tk.Frame(inner, bg=SURFACE)
        days_row.pack(fill="x", pady=(12, 0))
        tk.Label(days_row, text="Phase C days | Sá»‘ ngÃ y", bg=SURFACE, fg=INK, font=("Segoe UI", 10, "bold")).pack(side="left")
        tk.Spinbox(days_row, from_=0, to=365, textvariable=self.phase_c_days_var, width=8, font=("Consolas", 11), justify="center").pack(side="right")
        base_row = tk.Frame(inner, bg=SURFACE_2, padx=10, pady=10)
        base_row.pack(fill="x", pady=(10, 0))
        tk.Label(base_row, text="Base Excel | File ná»n append", bg=SURFACE_2, fg=INK, font=("Segoe UI", 10, "bold")).pack(anchor="w")
        tk.Label(base_row, textvariable=self.base_excel_var, bg=SURFACE_2, fg=MUTED, anchor="w", justify="left", wraplength=300, font=("Segoe UI", 8)).pack(fill="x", pady=(4, 6))
        pick_row = tk.Frame(base_row, bg=SURFACE_2)
        pick_row.pack(fill="x")
        self._action_button(pick_row, "Pick", "#475569", self.pick_base_excel, width=8).pack(side="left", padx=(0, 6))
        self._action_button(pick_row, "Latest", "#475569", self.use_latest_base_excel, width=8).pack(side="left", padx=(0, 6))
        self._action_button(pick_row, "Clear", "#475569", self.clear_base_excel, width=8).pack(side="left")

        outer2, inner2 = self._card(self.page_host, "Maintenance + Probe | Báº£o trÃ¬", "#F59E0B")
        outer2.pack(fill="x", padx=10, pady=(0, 8))
        grid = tk.Frame(inner2, bg=SURFACE)
        grid.pack(fill="x", pady=(12, 0))
        for col in range(2):
            grid.grid_columnconfigure(col, weight=1)
        self._action_button(grid, "Prepare | Chuáº©n bá»‹", "#0284C7", self.prepare_environment).grid(row=0, column=0, sticky="ew", padx=(0, 6), pady=(0, 8))
        self._action_button(grid, "Reset | LÃ m má»›i", WARN, self.reset_checkpoint).grid(row=0, column=1, sticky="ew", padx=(6, 0), pady=(0, 8))
        self._action_button(grid, "Backup | Sao lÆ°u", "#64748B", self.backup_project).grid(row=1, column=0, sticky="ew", padx=(0, 6), pady=(0, 8))
        self._action_button(grid, "Probe Headers", "#8B5CF6", self.probe_headers).grid(row=1, column=1, sticky="ew", padx=(6, 0), pady=(0, 8))
        backup_row = tk.Frame(inner2, bg=SURFACE_2, padx=10, pady=10)
        backup_row.pack(fill="x", pady=(4, 8))
        tk.Label(backup_row, text="Backup content | Ná»™i dung", bg=SURFACE_2, fg=INK, font=("Segoe UI", 10, "bold")).pack(anchor="w")
        tk.Entry(
            backup_row,
            textvariable=self.backup_content_var,
            bg="#09111F",
            fg=INK,
            insertbackground=INK,
            relief="flat",
            font=("Consolas", 10),
        ).pack(fill="x", pady=(6, 0))
        tk.Label(backup_row, text="dd.mm.yy.content.hh.mm.AM/PM", bg=SURFACE_2, fg=MUTED, font=("Segoe UI", 8), anchor="w").pack(fill="x", pady=(4, 0))
        probe_row = tk.Frame(inner2, bg=SURFACE)
        probe_row.pack(fill="x", pady=(4, 0))
        tk.OptionMenu(probe_row, self.probe_phase_var, *[p["id"] for p in PHASES]).pack(side="left")
        self._action_button(probe_row, "Probe Surface", "#A855F7", self.probe_surface, width=14).pack(side="right")

    def _build_task_board(self) -> None:
        assert self.page_host is not None
        outer, inner = self._card(self.page_host, "Task Lanes | TÃ¡c vá»¥", "#0EA5E9")
        outer.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        head = tk.Frame(inner, bg=SURFACE)
        head.pack(fill="x", pady=(12, 8))
        tk.Label(head, textvariable=self.task_lane_count, bg=SURFACE, fg=INK, font=("Segoe UI", 11, "bold")).pack(side="left")
        self._action_button(head, "Clear Done", "#1D4ED8", self.clear_finished_lanes, width=12).pack(side="right")

        canvas = tk.Canvas(inner, bg=SURFACE, highlightthickness=0, bd=0)
        scrollbar = tk.Scrollbar(inner, orient="vertical", command=canvas.yview)
        body = tk.Frame(canvas, bg=SURFACE)
        body.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=body, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        self.task_lane_body = body

    def _build_status_board(self) -> None:
        assert self.page_host is not None
        outer, inner = self._card(self.page_host, "Status + Shortcuts | Tráº¡ng thÃ¡i", "#8B5CF6")
        outer.pack(fill="x", padx=10, pady=(0, 8))

        stats = tk.Frame(inner, bg=SURFACE)
        stats.pack(fill="x", pady=(12, 8))
        for key in ("portal", "user", "excel", "probe"):
            row = tk.Frame(stats, bg=SURFACE)
            row.pack(fill="x", pady=3)
            tk.Label(row, text=f"{key.upper():<6}", bg=SURFACE, fg=MUTED, width=8, anchor="w", font=("Consolas", 10, "bold")).pack(side="left")
            label = tk.Label(row, text="-", bg=SURFACE, fg=INK, anchor="w", justify="left", wraplength=280, font=("Segoe UI", 9))
            label.pack(side="left", fill="x", expand=True)
            self.quick_stat_labels[key] = label

        paths = tk.Frame(inner, bg=SURFACE)
        paths.pack(fill="x", pady=(10, 0))
        for col in range(3):
            paths.grid_columnconfigure(col, weight=1)
        self._action_button(paths, "Config", "#334155", lambda: open_path(CONFIG_PATH)).grid(row=0, column=0, sticky="ew", padx=(0, 6), pady=(0, 8))
        self._action_button(paths, "Processed", "#334155", lambda: open_path(PROCESSED_ROOT)).grid(row=0, column=1, sticky="ew", padx=6, pady=(0, 8))
        self._action_button(paths, "Logs", "#334155", lambda: open_path(LOG_PATH.parent)).grid(row=0, column=2, sticky="ew", padx=(6, 0), pady=(0, 8))
        self._action_button(paths, "Checkpoint", "#334155", lambda: open_path(CHECKPOINT_PATH)).grid(row=1, column=0, sticky="ew", padx=(0, 6), pady=(0, 8))
        self._action_button(paths, "Backups", "#334155", lambda: open_path(MANUAL_BACKUP_ROOT)).grid(row=1, column=1, sticky="ew", padx=6, pady=(0, 8))
        self._action_button(paths, "Last Excel", "#334155", self.open_last_excel).grid(row=1, column=2, sticky="ew", padx=(6, 0), pady=(0, 8))
        self._action_button(paths, "Docs", "#334155", lambda: open_path(DOCS_DIR)).grid(row=2, column=0, sticky="ew", padx=(0, 6), pady=(0, 8))

    def _toggle_row(self, master: tk.Misc, text: str, variable: BooleanVar, *, accent: str) -> tk.Frame:
        row = tk.Frame(master, bg=SURFACE_2, padx=10, pady=10)
        card = tk.Frame(row, bg=accent, width=16, height=16)
        card.pack(side="left")
        card.pack_propagate(False)
        tk.Checkbutton(
            row, text=text, variable=variable, bg=SURFACE_2, fg=INK, activebackground=SURFACE_2,
            activeforeground=INK, selectcolor=accent, font=("Segoe UI", 10, "bold"), bd=0, highlightthickness=0
        ).pack(side="left", padx=(12, 0))
        return row

    def _action_button(self, master: tk.Misc, text: str, color: str, command, width: int = 14):
        return tk.Button(
            master, text=text, command=command, bg=color, fg="#FFFFFF", activebackground=color,
            activeforeground="#FFFFFF", relief="flat", bd=0, padx=12, pady=10,
            width=width, font=("Segoe UI", 10, "bold"), cursor="hand2"
        )

    def _tick_clock(self) -> None:
        self.clock_text.set(datetime.now().strftime("%d/%m/%Y  %I:%M:%S %p"))
        self.after(1000, self._tick_clock)

    def _refresh_status_cards(self) -> None:
        cfg = read_json(CONFIG_PATH)
        cp = read_json(CHECKPOINT_PATH)
        lock_payload = read_run_lock()
        portal_cfg = cfg.get("stc_portal", {})
        self.quick_stat_labels["portal"].configure(text=portal_cfg.get("url", "-"))
        self.quick_stat_labels["user"].configure(text=mask_value(portal_cfg.get("username", "")))
        latest_excel = Path(cp.get("last_excel", "")) if cp.get("last_excel") else latest_excel_file()
        self.quick_stat_labels["excel"].configure(text=str(latest_excel) if latest_excel and latest_excel.exists() else "-")
        probe = latest_probe_file()
        self.quick_stat_labels["probe"].configure(text=str(probe) if probe else "-")
        cp_phases = cp.get("phases", {})
        for phase_id, label in self.phase_count_labels.items():
            total = cp_phases.get(phase_id, {}).get("total_rows", 0)
            label.configure(text=f"{total} rows")
            frame = self.phase_card_frames.get(phase_id)
            if frame:
                frame.configure(bg=SURFACE_2 if self.phase_vars[phase_id].get() else PANEL)

        self.active_tasks = sum(1 for task in self.tasks.values() if task.status in {"QUEUED", "RUNNING"})
        self.task_lane_count.set(f"{len(self.tasks)} tasks | {self.active_tasks} active")
        if self.active_tasks:
            self.app_state.set("MULTI-RUN", ACCENT)
            self.header_text.set("Parallel lanes running | CÃ¡c lane Ä‘ang cháº¡y song song")
        else:
            self.app_state.set("IDLE", SUCCESS)
            self.header_text.set("Ready to spawn tasks | Sáºµn sÃ ng táº¡o task")
        self._refresh_main_flow_guard(lock_payload)
        self.after(1200, self._refresh_status_cards)

    def _refresh_main_flow_guard(self, lock_payload: dict) -> None:
        active = is_run_lock_active(lock_payload)
        local_machine = socket.gethostname()
        machine = str(lock_payload.get("machine", "") or "").strip()
        if active:
            same_machine = machine.lower() == local_machine.lower()
            if same_machine:
                self.main_flow_state.set("RUNNING HERE", WARN)
                self.main_flow_text.set("Cannot start main flow now | Main flow Ä‘ang cháº¡y trÃªn mÃ¡y nÃ y")
            else:
                self.main_flow_state.set("OTHER MACHINE", ERROR)
                self.main_flow_text.set(
                    f"Cannot start main flow now | CÃ³ mÃ¡y khÃ¡c Ä‘ang cháº¡y: {machine or 'unknown'}"
                )
            self._set_main_flow_buttons_enabled(False)
            return

        self.main_flow_state.set("CAN START", SUCCESS)
        self.main_flow_text.set("Can start main flow now | CÃ³ thá»ƒ khá»Ÿi cháº¡y")
        self._set_main_flow_buttons_enabled(True)

    def _set_main_flow_buttons_enabled(self, enabled: bool) -> None:
        state = "normal" if enabled else "disabled"
        if self.run_selected_btn is not None:
            self.run_selected_btn.configure(state=state)
        if self.run_all_btn is not None:
            self.run_all_btn.configure(state=state)
        for btn in self.phase_spawn_buttons.values():
            btn.configure(state=state)

    def _pump_events(self) -> None:
        while True:
            try:
                task_id, kind, payload = self.event_queue.get_nowait()
            except queue.Empty:
                break
            task = self.tasks.get(task_id)
            if task is None:
                continue
            if kind == "line":
                self._append_task_log(task, payload)
            elif kind == "status":
                self._set_task_status(task, payload)
            elif kind == "done":
                self._finalize_task(task, payload)
        self.after(120, self._pump_events)

    def _append_task_log(self, task: TaskHandle, message: str) -> None:
        stamp = datetime.now().strftime("%H:%M:%S")
        line = f"[{stamp}] {message}"
        task.lines.append(line)
        if task.widget_log is not None:
            task.widget_log.configure(state="normal")
            task.widget_log.insert("end", line + "\n")
            task.widget_log.configure(state="disabled")
            task.widget_log.see("end")

    def _set_task_status(self, task: TaskHandle, status: str) -> None:
        mapping = {
            "QUEUED": (IDLE, "QUEUED"),
            "PREPARING": (WARN, "PREPARING"),
            "RUNNING": (ACCENT, "RUNNING"),
            "STOPPING": (WARN, "STOPPING"),
            "DONE": (SUCCESS, "DONE"),
            "STOPPED": (WARN, "STOPPED"),
            "ERROR": (ERROR, "ERROR"),
        }
        color, label = mapping.get(status, (IDLE, status))
        task.status = status
        task.color = color
        if task.widget_status is not None:
            task.widget_status.configure(text=label, bg=color)

    def _finalize_task(self, task: TaskHandle, payload: str) -> None:
        if payload == "ok":
            self._set_task_status(task, "DONE")
        elif payload == "stopped":
            self._set_task_status(task, "STOPPED")
        else:
            self._set_task_status(task, "ERROR")
        if task.widget_meta is not None:
            task.widget_meta.configure(text=f"{task.title}  |  {task.task_id}")
        if task.widget_open is not None:
            task.widget_open.configure(state="normal")

    def _collect_selected_phases(self) -> list[str]:
        return [phase["id"] for phase in PHASES if self.phase_vars[phase["id"]].get()]

    def _next_task_id(self, prefix: str) -> str:
        self.task_counter += 1
        return f"{prefix}-{datetime.now().strftime('%H%M%S')}-{self.task_counter:02d}"

    def _create_task_lane(self, task: TaskHandle) -> None:
        assert self.task_lane_body is not None
        outer = tk.Frame(self.task_lane_body, bg=task.color, padx=2, pady=2)
        outer.pack(fill="x", pady=6)
        inner = tk.Frame(outer, bg=SURFACE_2, padx=12, pady=12)
        inner.pack(fill="both", expand=True)

        head = tk.Frame(inner, bg=SURFACE_2)
        head.pack(fill="x")
        tk.Label(head, text=task.title, bg=SURFACE_2, fg=INK, font=("Segoe UI", 11, "bold")).pack(side="left")
        status = tk.Label(head, text="QUEUED", bg=IDLE, fg="#FFFFFF", font=("Segoe UI", 9, "bold"), padx=8, pady=4)
        status.pack(side="right")
        meta = tk.Label(inner, text=task.task_id, bg=SURFACE_2, fg=MUTED, font=("Consolas", 9), anchor="w")
        meta.pack(fill="x", pady=(4, 8))

        buttons = tk.Frame(inner, bg=SURFACE_2)
        buttons.pack(fill="x", pady=(0, 8))
        tk.Button(buttons, text="Stop", command=lambda tid=task.task_id: self.stop_task(tid), bg=ERROR, fg="#FFFFFF",
                  activebackground=ERROR, activeforeground="#FFFFFF", relief="flat", bd=0, padx=10, pady=6,
                  font=("Segoe UI", 9, "bold"), cursor="hand2").pack(side="left")
        open_btn = tk.Button(buttons, text="Open Last Excel", command=self.open_last_excel, bg="#334155", fg="#FFFFFF",
                             activebackground="#334155", activeforeground="#FFFFFF", relief="flat", bd=0, padx=10, pady=6,
                             font=("Segoe UI", 9, "bold"), cursor="hand2", state="disabled")
        open_btn.pack(side="left", padx=(8, 0))

        log = scrolledtext.ScrolledText(inner, height=10, bg="#09111F", fg="#D6E4FF", insertbackground="#D6E4FF",
                                        relief="flat", borderwidth=0, font=("Consolas", 9), wrap="word", padx=10, pady=10)
        log.pack(fill="both", expand=True)
        log.configure(state="disabled")

        task.widget_log = log
        task.widget_status = status
        task.widget_meta = meta
        task.widget_open = open_btn

    def _spawn_task(self, title: str, prefix: str, worker) -> None:
        task = TaskHandle(task_id=self._next_task_id(prefix), title=title)
        self.tasks[task.task_id] = task
        self._create_task_lane(task)
        thread = threading.Thread(target=worker, args=(task,), daemon=True)
        thread.start()

    def _run_subprocess_for_task(self, task: TaskHandle, cmd: list[str], *, status: str) -> int:
        self.event_queue.put((task.task_id, "status", status))
        self.event_queue.put((task.task_id, "line", " ".join(cmd)))
        creationflags = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
        task.process = subprocess.Popen(
            cmd, cwd=str(ROOT), stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, encoding="utf-8", errors="replace", bufsize=1, creationflags=creationflags
        )
        assert task.process.stdout is not None
        for line in task.process.stdout:
            self.event_queue.put((task.task_id, "line", line.rstrip()))
        return task.process.wait()

    def _run_prepare_then_scrape(self, task: TaskHandle, phases: list[str]) -> None:
        try:
            if self.delete_old_var.get():
                deleted = delete_old_excels()
                self.event_queue.put((task.task_id, "line", f"Deleted {deleted} old Excel file(s)."))

            if self.prepare_before_run_var.get():
                rc = self._run_subprocess_for_task(task, ["cmd.exe", "/c", str(SETUP_BAT), "prepare"], status="PREPARING")
                if rc != 0 or task.stop_requested:
                    self.event_queue.put((task.task_id, "done", "stopped" if task.stop_requested else "error"))
                    return

            cmd = [str(VENV_PYTHON), str(SCRAPER_SCRIPT), "--date-scope-days", str(self.phase_c_days_var.get())]
            base_excel = self.base_excel_var.get().strip()
            if base_excel:
                cmd.extend(["--base-excel", base_excel])
            if self.reset_before_run_var.get():
                cmd.append("--reset-checkpoint")
            if len(phases) == 1:
                cmd.extend(["--phase", phases[0]])
            elif phases:
                cmd.extend(["--phases", ",".join(phases)])
            rc = self._run_subprocess_for_task(task, cmd, status="RUNNING")
            self.event_queue.put((task.task_id, "done", "ok" if rc == 0 and not task.stop_requested else ("stopped" if task.stop_requested else "error")))
        except Exception as exc:
            self.event_queue.put((task.task_id, "line", f"ERROR: {exc}"))
            self.event_queue.put((task.task_id, "done", "error"))

    def _run_simple_command(self, task: TaskHandle, cmd: list[str], *, status: str = "RUNNING") -> None:
        try:
            rc = self._run_subprocess_for_task(task, cmd, status=status)
            self.event_queue.put((task.task_id, "done", "ok" if rc == 0 and not task.stop_requested else ("stopped" if task.stop_requested else "error")))
        except Exception as exc:
            self.event_queue.put((task.task_id, "line", f"ERROR: {exc}"))
            self.event_queue.put((task.task_id, "done", "error"))

    def _main_flow_launch_allowed(self) -> tuple[bool, str]:
        lock_payload = read_run_lock()
        if not is_run_lock_active(lock_payload):
            return True, ""
        machine = str(lock_payload.get("machine", "") or "unknown").strip()
        local_machine = socket.gethostname()
        if machine.lower() == local_machine.lower():
            return False, "Main flow Ä‘ang cháº¡y trÃªn mÃ¡y nÃ y."
        return False, f"CÃ³ mÃ¡y khÃ¡c Ä‘ang cháº¡y main flow: {machine}."

    def run_selected(self) -> None:
        allowed, reason = self._main_flow_launch_allowed()
        if not allowed:
            messagebox.showwarning("Cannot start main flow", reason)
            return
        phases = self._collect_selected_phases()
        if not phases:
            messagebox.showinfo("Chá»n phase", "HÃ£y chá»n Ã­t nháº¥t má»™t phase.")
            return
        label = " + ".join(PHASE_BY_ID[phase]["code"] for phase in phases)
        self._spawn_task(f"Run phases {label}", "RUN", lambda task: self._run_prepare_then_scrape(task, phases))

    def run_all(self) -> None:
        for phase in PHASES:
            self.phase_vars[phase["id"]].set(True)
        self.run_selected()

    def run_phase(self, phase_id: str) -> None:
        allowed, reason = self._main_flow_launch_allowed()
        if not allowed:
            messagebox.showwarning("Cannot start main flow", reason)
            return
        phase = PHASE_BY_ID[phase_id]
        self._spawn_task(f"Run {phase['title']}", f"P{phase['code']}", lambda task: self._run_prepare_then_scrape(task, [phase_id]))

    def prepare_environment(self) -> None:
        self._spawn_task("Prepare environment", "PREP", lambda task: self._run_simple_command(task, ["cmd.exe", "/c", str(SETUP_BAT), "prepare"], status="PREPARING"))

    def reset_checkpoint(self) -> None:
        if not messagebox.askyesno("Reset checkpoint", "XoÃ¡ checkpoint hiá»‡n táº¡i?"):
            return
        self._spawn_task("Reset checkpoint", "RESET", lambda task: self._run_simple_command(task, [str(VENV_PYTHON), str(SCRAPER_SCRIPT), "--reset-checkpoint"], status="RUNNING"))

    def backup_project(self) -> None:
        content = self.backup_content_var.get().strip() or "manual"
        self._spawn_task(f"Manual backup {content}", "BKP", lambda task: self._run_manual_backup(task, content))

    def _run_manual_backup(self, task: TaskHandle, content: str) -> None:
        try:
            self.event_queue.put((task.task_id, "status", "RUNNING"))
            self.event_queue.put((task.task_id, "line", f"Creating manual snapshot with content='{content}'"))
            snapshot_dir = create_manual_snapshot(content)
            self.event_queue.put((task.task_id, "line", f"Snapshot created: {snapshot_dir}"))
            self.event_queue.put((task.task_id, "line", f"Convention: {snapshot_dir.name}"))
            self.event_queue.put((task.task_id, "done", "ok"))
        except Exception as exc:
            self.event_queue.put((task.task_id, "line", f"ERROR: {exc}"))
            self.event_queue.put((task.task_id, "done", "error"))

    def probe_headers(self) -> None:
        def worker(task: TaskHandle) -> None:
            try:
                if self.prepare_before_run_var.get():
                    rc = self._run_subprocess_for_task(task, ["cmd.exe", "/c", str(SETUP_BAT), "prepare"], status="PREPARING")
                    if rc != 0 or task.stop_requested:
                        self.event_queue.put((task.task_id, "done", "stopped" if task.stop_requested else "error"))
                        return
                self._run_simple_command(task, [str(VENV_PYTHON), str(SCRAPER_SCRIPT), "--probe-live-headers"], status="RUNNING")
            except Exception as exc:
                self.event_queue.put((task.task_id, "line", f"ERROR: {exc}"))
                self.event_queue.put((task.task_id, "done", "error"))
        self._spawn_task("Probe live headers", "PROBE", worker)

    def probe_surface(self) -> None:
        phase_id = self.probe_phase_var.get()
        self._spawn_task(f"Probe surface {phase_id}", "SURF", lambda task: self._run_probe_surface(task, phase_id))

    def _run_probe_surface(self, task: TaskHandle, phase_id: str) -> None:
        try:
            if self.prepare_before_run_var.get():
                rc = self._run_subprocess_for_task(task, ["cmd.exe", "/c", str(SETUP_BAT), "prepare"], status="PREPARING")
                if rc != 0 or task.stop_requested:
                    self.event_queue.put((task.task_id, "done", "stopped" if task.stop_requested else "error"))
                    return
            self._run_simple_command(task, [str(VENV_PYTHON), str(SCRAPER_SCRIPT), "--probe-phase-surface", phase_id], status="RUNNING")
        except Exception as exc:
            self.event_queue.put((task.task_id, "line", f"ERROR: {exc}"))
            self.event_queue.put((task.task_id, "done", "error"))

    def stop_task(self, task_id: str) -> None:
        task = self.tasks.get(task_id)
        if task is None or task.process is None:
            return
        task.stop_requested = True
        self.event_queue.put((task.task_id, "status", "STOPPING"))
        try:
            task.process.terminate()
            self.event_queue.put((task.task_id, "line", "Stop requested."))
        except Exception as exc:
            self.event_queue.put((task.task_id, "line", f"Stop failed: {exc}"))

    def stop_all_tasks(self) -> None:
        for task_id in list(self.tasks):
            self.stop_task(task_id)

    def clear_finished_lanes(self) -> None:
        remove_ids = [task_id for task_id, task in self.tasks.items() if task.status in {"DONE", "STOPPED", "ERROR"}]
        for task_id in remove_ids:
            task = self.tasks.pop(task_id, None)
            if task and task.widget_log is not None:
                parent = task.widget_log.master.master
                parent.destroy()

    def open_last_excel(self) -> None:
        excel = latest_excel_file()
        if excel is None:
            messagebox.showinfo("Last Excel", "ChÆ°a cÃ³ file Excel nÃ o.")
            return
        open_path(excel)

    def pick_base_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="Select base Excel",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialdir=str(PROCESSED_ROOT if PROCESSED_ROOT.exists() else ROOT),
        )
        if path:
            self.base_excel_var.set(path)

    def use_latest_base_excel(self) -> None:
        latest = latest_excel_file()
        self.base_excel_var.set(str(latest) if latest else "")

    def clear_base_excel(self) -> None:
        self.base_excel_var.set("")


def main() -> int:
    app = ControlCenter()
    app.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

