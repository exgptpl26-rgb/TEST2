from __future__ import annotations

import json
import os
import queue
import shutil
import subprocess
import threading
import time
import uuid
from collections import deque
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from tkinter import BOTH, END, LEFT, RIGHT, VERTICAL, X, Y, filedialog, messagebox, ttk
import tkinter as tk


ROOT_DIR = Path(__file__).resolve().parents[2]
LOGS_DIR = ROOT_DIR / "logs"
TASK_LOG_DIR = LOGS_DIR / "control_center_tasks"
BACKUP_DIR = ROOT_DIR / "backup" / "operator_snapshots"
RUNNER_LOCK_PATH = LOGS_DIR / "daily_task_vb_den.runner.lock"
MONITOR_LOCK_PATH = LOGS_DIR / "task_progress_monitor.lock"
PROGRESS_STATE_PATH = LOGS_DIR / "task_progress_state.json"
RUNTIME_LOG_PATH = LOGS_DIR / "task_runtime.log"
CONFIG_PATH = ROOT_DIR / "config.json"
CHECKPOINT_PATH = ROOT_DIR / "checkpoint_new_portal.json"
OUTPUT_HINT_PATH = ROOT_DIR / "global_output_path.txt"
ADAPTIVE_TIMING_PATH = ROOT_DIR / "adaptive_timing.json"
TELEMETRY_PATH = ROOT_DIR / "behavior_telemetry.json"
BEHAVIOR_EVENTS_PATH = ROOT_DIR / "behavior_events.csv"
PROCESSED_DIR = ROOT_DIR / "processed"
DOC_PATH = ROOT_DIR / "docs" / "STC_VB_DEN_PORTABLE_FULL.md"
GUI_LOCK_PATH = LOGS_DIR / "control_center.lock"
PROCESS_ALIVE_CACHE: dict[int, tuple[float, bool]] = {}
LOCK_PID_CACHE: dict[str, tuple[float, int]] = {}


def ensure_dirs() -> None:
    LOGS_DIR.mkdir(exist_ok=True)
    TASK_LOG_DIR.mkdir(exist_ok=True)
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)


def safe_read_json(path: Path) -> dict:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}


def safe_read_text(path: Path) -> str:
    try:
        return path.read_text(encoding="utf-8").strip()
    except Exception:
        return ""


def local_machine_name() -> str:
    return str(os.environ.get("COMPUTERNAME", "") or "").strip().lower()


def lock_is_foreign(payload: dict) -> bool:
    lock_machine = str(payload.get("machine", "") or "").strip().lower()
    local_machine = local_machine_name()
    return bool(lock_machine and local_machine and lock_machine != local_machine)


def process_alive(pid: int) -> bool:
    if pid <= 0:
        return False
    now = time.time()
    cached = PROCESS_ALIVE_CACHE.get(str(pid))
    if cached and now - cached[0] < 2.0:
        return cached[1]
    try:
        result = subprocess.run(
            ["tasklist", "/FI", f"PID eq {pid}"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            check=False,
        )
    except Exception:
        return False
    alive = str(pid) in (result.stdout or "")
    PROCESS_ALIVE_CACHE[str(pid)] = (now, alive)
    return alive


def read_lock_pid(path: Path) -> int:
    cache_key = str(path)
    now = time.time()
    cached = LOCK_PID_CACHE.get(cache_key)
    if cached and now - cached[0] < 2.0:
        return cached[1]
    payload = safe_read_json(path)
    if lock_is_foreign(payload):
        LOCK_PID_CACHE[cache_key] = (now, -1)
        return -1
    try:
        pid = int(payload.get("pid", 0) or 0)
    except Exception:
        pid = 0
    resolved = pid if process_alive(pid) else 0
    LOCK_PID_CACHE[cache_key] = (now, resolved)
    return resolved


def read_lock_payload(path: Path) -> dict:
    return safe_read_json(path)


def quote_cmd_part(value: str) -> str:
    return f'"{value}"' if " " in value or "\t" in value else value


def windows_tree_kill(pid: int) -> None:
    if pid <= 0:
        return
    subprocess.run(
        ["taskkill", "/PID", str(pid), "/T", "/F"],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        check=False,
    )


def force_clean_project_runtime() -> tuple[list[int], list[str]]:
    killed: list[int] = []
    failed: list[str] = []
    candidate_pids: set[int] = set()
    for lock_path in (RUNNER_LOCK_PATH, MONITOR_LOCK_PATH):
        pid = read_lock_pid(lock_path)
        if pid > 0:
            candidate_pids.add(pid)

    escaped_root = str(ROOT_DIR).replace("'", "''")
    ps_script = (
        "Get-CimInstance Win32_Process | "
        "Where-Object { "
        "$_.CommandLine -and "
        "($_.CommandLine -like '*daily_task_vb_den.py*' -or $_.CommandLine -like '*stc_progress_monitor.py*') -and "
        f"$_.CommandLine -like '*{escaped_root}*' "
        "} | Select-Object -ExpandProperty ProcessId"
    )
    try:
        result = subprocess.run(
            ["powershell.exe", "-NoProfile", "-Command", ps_script],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            check=False,
        )
        for line in (result.stdout or "").splitlines():
            line = line.strip()
            if line.isdigit():
                candidate_pids.add(int(line))
    except Exception as exc:
        failed.append(f"scan:{exc}")

    for pid in sorted(candidate_pids, reverse=True):
        try:
            windows_tree_kill(pid)
            killed.append(pid)
        except Exception as exc:
            failed.append(f"{pid}:{exc}")

    for lock_path in (RUNNER_LOCK_PATH, MONITOR_LOCK_PATH):
        try:
            if lock_path.exists():
                lock_path.unlink()
        except Exception as exc:
            failed.append(f"{lock_path.name}:{exc}")
    return killed, failed


def launch_args_for_action(action: str, context_preset: str, ocr_input: str, ocr_group: bool, ocr_resume: bool) -> list[str]:
    if action == "prepare":
        return ["setup.bat", "prepare"]
    if action == "run":
        return ["setup.bat", "run"]
    if action == "run-watch":
        return ["setup.bat", "run-watch"]
    if action == "docs":
        return ["setup.bat", "docs"]
    if action == "context":
        return ["setup.bat", "headroom-context", "--preset", context_preset]
    if action == "ocr-core":
        return ["setup.bat", "ocr-setup"]
    if action == "ocr-advanced":
        return ["setup.bat", "ocr-setup-advanced"]
    if action == "ocr-scan":
        args = ["setup.bat", "ocr-scan", "--input", ocr_input]
        if ocr_group:
            args.append("--group")
        if ocr_resume:
            args.append("--resume")
        return args
    raise ValueError(f"Unsupported action: {action}")


def build_runtime_env(mode: str, date_days: str, after_excel: str, output_dir: str) -> dict[str, str]:
    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    env["STC_MODE"] = mode
    env["STC_DATE_SCOPE_DAYS"] = date_days
    env["STC_DOWNLOAD_CHOICE"] = after_excel
    env["STC_POPUP_MODE"] = "log_only"
    if output_dir.strip():
        env["STC_OUTPUT_ROOT_CHOICE"] = output_dir.strip()
        env["STC_AUTO_OUTPUT_DEFAULT"] = "0"
    else:
        env["STC_AUTO_OUTPUT_DEFAULT"] = "1"
    return env


def sanitize_backup_label(raw: str) -> str:
    cleaned = "".join(ch if ch.isalnum() or ch in "._-" else "_" for ch in (raw or "").strip()).strip("._ ")
    return cleaned or "manual_state"


def copy_tree_filtered(src: Path, dst: Path, patterns: tuple[str, ...]) -> int:
    copied = 0
    for pattern in patterns:
        for item in src.rglob(pattern):
            if not item.is_file():
                continue
            rel = item.relative_to(src)
            target = dst / rel
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(item, target)
            copied += 1
    return copied


def build_backup(note: str, excel_only: bool, logger) -> int:
    stamp = datetime.now().strftime("%d.%m.%y")
    clock = datetime.now().strftime("%I.%M.%p")
    suffix = "excel_only" if excel_only else "full_state"
    label = sanitize_backup_label(note)
    snapshot_dir = BACKUP_DIR / f"{stamp}.{label}.{suffix}.{clock}"
    snapshot_dir.mkdir(parents=True, exist_ok=True)
    logger(f"[backup] target: {snapshot_dir}")

    if excel_only:
        target = snapshot_dir / "processed"
        target.mkdir(parents=True, exist_ok=True)
        copied = copy_tree_filtered(PROCESSED_DIR, target, ("*.xlsx", "*.xlsm", "*.xls", "*.csv")) if PROCESSED_DIR.exists() else 0
        if copied == 0:
            logger("[warn] no Excel-like files found under processed/")
        else:
            logger(f"[done] copied {copied} Excel-like files")
    else:
        for src, rel in (
            (CONFIG_PATH, "config.json"),
            (CHECKPOINT_PATH, "checkpoint_new_portal.json"),
            (PROGRESS_STATE_PATH, "logs/task_progress_state.json"),
            (RUNTIME_LOG_PATH, "logs/task_runtime.log"),
            (OUTPUT_HINT_PATH, "global_output_path.txt"),
            (ADAPTIVE_TIMING_PATH, "adaptive_timing.json"),
            (TELEMETRY_PATH, "behavior_telemetry.json"),
            (BEHAVIOR_EVENTS_PATH, "behavior_events.csv"),
        ):
            if not src.exists():
                logger(f"[skip] missing file: {rel}")
                continue
            target = snapshot_dir / rel
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, target)
            logger(f"[copied] {rel}")
        if PROCESSED_DIR.exists():
            shutil.copytree(PROCESSED_DIR, snapshot_dir / "processed", dirs_exist_ok=True)
            logger("[copied] processed/")

    manifest = {
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "label": label,
        "mode": "excel_only" if excel_only else "full",
        "snapshot_dir": str(snapshot_dir),
        "convention": "dd.mm.yy.content.hh.mm.AM or PM",
    }
    (snapshot_dir / "backup_manifest.json").write_text(json.dumps(manifest, indent=2, ensure_ascii=False), encoding="utf-8")
    logger("[done] manifest written")
    return 0


@dataclass
class TaskRecord:
    task_id: str
    title: str
    action: str
    status: str = "QUEUED"
    pid: int = 0
    created_at: str = field(default_factory=lambda: datetime.now().strftime("%H:%M:%S"))
    lines: deque[str] = field(default_factory=lambda: deque(maxlen=3000))
    log_path: Path = field(default_factory=Path)
    process: subprocess.Popen | None = None
    background_thread: threading.Thread | None = None

    def append(self, line: str) -> None:
        clean = line.rstrip("\r\n")
        self.lines.append(clean)
        if self.log_path:
            self.log_path.parent.mkdir(parents=True, exist_ok=True)
            with self.log_path.open("a", encoding="utf-8") as handle:
                handle.write(clean + "\n")


class ControlCenterApp:
    def __init__(self) -> None:
        ensure_dirs()
        self.root = tk.Tk()
        self.root.title("STC VB Den Control Center")
        self.root.geometry("1320x780")
        self.root.minsize(1100, 680)
        self.root.configure(bg="#e8edf2")
        self.queue: queue.Queue[tuple[str, str, str]] = queue.Queue()
        self.tasks: dict[str, TaskRecord] = {}
        self.task_order: list[str] = []
        self.selected_task_id: str | None = None

        self.var_run_mode = tk.StringVar(value="run")
        self.var_excel_mode = tk.StringVar(value="2")
        self.var_date_days = tk.StringVar(value="0")
        self.var_after_excel = tk.StringVar(value="1")
        self.var_output_dir = tk.StringVar(value=safe_read_text(OUTPUT_HINT_PATH))
        self.var_ocr_mode = tk.StringVar(value="ocr-core")
        self.var_ocr_input = tk.StringVar(value="")
        self.var_ocr_group = tk.BooleanVar(value=False)
        self.var_ocr_resume = tk.BooleanVar(value=True)
        self.var_backup_note = tk.StringVar(value="manual_state")
        self.var_backup_mode = tk.StringVar(value="full")
        self.var_context_preset = tk.StringVar(value="core")
        self.var_runtime = tk.StringVar(value="")
        self.var_shared_status = tk.StringVar(value="")
        self.excel_help_expanded = tk.BooleanVar(value=False)
        self.after_excel_help_expanded = tk.BooleanVar(value=False)

        self.build_ui()
        self.claim_gui_lock()
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.bind("<Return>", self.on_enter)
        self.root.after(300, self.process_queue)
        self.runtime_timer_scheduled = False
        self.schedule_runtime_refresh()

    def build_ui(self) -> None:
        header = tk.Frame(self.root, bg="#12304d", height=86)
        header.pack(fill=X, padx=10, pady=(10, 8))
        header.pack_propagate(False)
        tk.Label(header, text="STC VB Den Control Center", font=("Segoe UI", 18, "bold"), fg="white", bg="#12304d").pack(anchor="w", padx=16, pady=(14, 0))
        tk.Label(
            header,
            text="Mot cua so dieu khien duy nhat. Runtime live nam ben phai, tac vu ho tro chay song song ben duoi.",
            font=("Segoe UI", 10),
            fg="#d8e6f3",
            bg="#12304d",
        ).pack(anchor="w", padx=16, pady=(4, 0))

        self.shared_warning = tk.Frame(self.root, bg="#ecfdf5", highlightbackground="#10b981", highlightthickness=1)
        self.shared_warning.pack(fill=X, padx=10, pady=(0, 8))
        self.shared_warning_label = tk.Label(
            self.shared_warning,
            textvariable=self.var_shared_status,
            font=("Segoe UI", 9, "bold"),
            fg="#065f46",
            bg="#ecfdf5",
            justify=LEFT,
            wraplength=1120,
            padx=12,
            pady=8,
        )
        self.shared_warning_label.pack(fill=X)

        body = tk.PanedWindow(self.root, orient=tk.HORIZONTAL, sashwidth=6, bg="#e8edf2")
        body.pack(fill=BOTH, expand=True, padx=10, pady=(0, 10))
        self.main_pane = body

        left_holder = tk.Frame(body, bg="#e8edf2")
        right = tk.Frame(body, bg="#e8edf2")
        body.add(left_holder, minsize=620, stretch="always")
        body.add(right, minsize=420)

        canvas = tk.Canvas(left_holder, bg="#e8edf2", highlightthickness=0)
        self.left_canvas = canvas
        scrollbar = ttk.Scrollbar(left_holder, orient=VERTICAL, command=canvas.yview)
        self.left_content = tk.Frame(canvas, bg="#e8edf2")
        self.left_content.bind(
            "<Configure>",
            lambda _e: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        canvas.create_window((0, 0), window=self.left_content, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side=LEFT, fill=BOTH, expand=True)
        scrollbar.pack(side=RIGHT, fill=Y)
        self.bind_mousewheel(canvas)

        self.run_frame = self.section(self.left_content, "1. RUN MAIN FLOW", "Flow chinh cua project. Enter de start flow dang chon.", "#2d6cdf")
        self.combo(self.run_frame, self.var_run_mode, [("run", "Run hidden | Chay nen"), ("run-watch", "Run watch | Mo browser")], 0)
        self.grid_labeled_combo(self.run_frame, "Excel mode | Che do Excel", self.var_excel_mode, ["1", "2", "3", "4"], 1, 0)
        tk.Label(
            self.run_frame,
            text="Quick note: 1=ghi tiep, 2=resume, 3=tao file moi, 4=xoa Excel cu va ghi lai tu dau.",
            font=("Segoe UI", 8),
            fg="#475569",
            bg="white",
            justify=LEFT,
            wraplength=380,
        ).grid(row=3, column=0, sticky="w", pady=(4, 0))
        self.grid_labeled_combo(self.run_frame, "Date days | So ngay", self.var_date_days, ["0", "3", "5", "7", "15", "30"], 1, 1)
        self.excel_help_box = tk.Frame(self.run_frame, bg="#f8fafc", highlightbackground="#cbd5e1", highlightthickness=1)
        self.excel_help_box.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        excel_help_bar = tk.Frame(self.excel_help_box, bg="#f8fafc")
        excel_help_bar.pack(fill=X, padx=8, pady=8)
        excel_help_bar.columnconfigure(0, weight=1)
        tk.Label(
            excel_help_bar,
            text="Excel mode guide | Giai thich nhanh",
            font=("Segoe UI", 9, "bold"),
            fg="#334155",
            bg="#f8fafc",
        ).grid(row=0, column=0, sticky="w")
        self.btn_excel_help = tk.Button(
            excel_help_bar,
            text="Show details [+]",
            command=self.toggle_excel_help,
            font=("Segoe UI", 8, "bold"),
            bg="#e2e8f0",
            fg="#1e293b",
            relief="flat",
            padx=10,
            pady=4,
        )
        self.btn_excel_help.grid(row=0, column=1, sticky="e")
        self.excel_help_panel = tk.Label(
            self.excel_help_box,
            text=(
                "Excel mode guide | Giai thich chi tiet:\n"
                "1 = Ghi tiep moi | Append new data into latest mode1 file.\n"
                "    Mode mac dinh. Dung khi ban muon tiep tuc ghi them du lieu moi vao file dang dung.\n"
                "2 = Resume download | Continue interrupted scrape/download by checkpoint.\n"
                "    Day la mode noi tiep task dang do, khong phai mode xuat Excel moi.\n"
                "3 = Tao file moi | Keep old file and create a new mode3 file.\n"
                "    Dung khi muon tach mot file ket qua moi ma khong de len file cu.\n"
                "4 = Ghi lai tu dau | Delete old Excel output and rebuild from scratch.\n"
                "    Dung khi muon lam sach file Excel cu trong output roi chay lai tu dau."
            ),
            font=("Segoe UI", 8),
            fg="#5f7286",
            bg="#f8fafc",
            justify=LEFT,
            wraplength=380,
            padx=8,
            pady=0,
        )
        self.grid_labeled_combo(self.run_frame, "After Excel | Sau Excel", self.var_after_excel, [("1", "1 | Continue download"), ("2", "2 | Save Excel only"), ("3", "3 | Stop after Excel")], 2, 0, colspan=2)
        self.after_excel_help_box = tk.Frame(self.run_frame, bg="#f8fafc", highlightbackground="#cbd5e1", highlightthickness=1)
        self.after_excel_help_box.grid(row=5, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        after_excel_help_bar = tk.Frame(self.after_excel_help_box, bg="#f8fafc")
        after_excel_help_bar.pack(fill=X, padx=8, pady=8)
        after_excel_help_bar.columnconfigure(0, weight=1)
        tk.Label(
            after_excel_help_bar,
            text="After Excel / Excel download guide",
            font=("Segoe UI", 9, "bold"),
            fg="#334155",
            bg="#f8fafc",
        ).grid(row=0, column=0, sticky="w")
        self.btn_after_excel_help = tk.Button(
            after_excel_help_bar,
            text="Show details [+]",
            command=self.toggle_after_excel_help,
            font=("Segoe UI", 8, "bold"),
            bg="#e2e8f0",
            fg="#1e293b",
            relief="flat",
            padx=10,
            pady=4,
        )
        self.btn_after_excel_help.grid(row=0, column=1, sticky="e")
        self.after_excel_help_panel = tk.Label(
            self.after_excel_help_box,
            text=(
                "After Excel / Excel download guide:\n"
                "1 = Continue download | Tiep tuc download ngay sau khi da tao/xuat Excel.\n"
                "    Dung cho run day du: scrape -> Excel -> tai file vat ly.\n"
                "2 = Save Excel only | Chi luu/xuat Excel, chua tai file.\n"
                "    Dung khi muon giu/kiem tra file Excel truoc, hoac de bo qua pha download hien tai.\n"
                "3 = Stop after Excel | Dung sau buoc Excel.\n"
                "    Dung khi chi can tao Excel/checkpoint roi ket thuc task, khong di tiep sang pha download."
            ),
            font=("Segoe UI", 8),
            fg="#5f7286",
            bg="#f8fafc",
            justify=LEFT,
            wraplength=380,
            padx=8,
            pady=0,
        )
        self.action_button(self.run_frame, "START MAIN FLOW (Enter)", "#2d6cdf", self.start_main_flow).grid(row=7, column=0, columnspan=2, sticky="ew", pady=(10, 0))

        output_frame = self.section(self.left_content, "2. OUTPUT FOLDER", "De trong de dung folder da luu. Doi folder truoc khi run neu can.", "#11876f")
        self.entry_with_browse(output_frame, self.var_output_dir, self.pick_output_dir)

        support_frame = self.section(self.left_content, "3. SUPPORT TASKS", "Tac vu bo tro. Khong ngat runtime chinh.", "#7b47d8")
        self.combo(support_frame, self.var_ocr_mode, [("ocr-core", "OCR core | Cai OCR co ban"), ("ocr-advanced", "OCR advanced | Cai OCR nang cao"), ("ocr-scan", "OCR scan | Quet PDF")], 0)
        self.entry_with_browse(support_frame, self.var_ocr_input, self.pick_ocr_input, row=1)
        flags = tk.Frame(support_frame, bg="white")
        flags.grid(row=2, column=0, sticky="w", pady=(4, 0))
        tk.Checkbutton(flags, text="Resume | Tiep tuc", variable=self.var_ocr_resume, bg="white").pack(side=LEFT)
        tk.Checkbutton(flags, text="Group | Gom nhom", variable=self.var_ocr_group, bg="white").pack(side=LEFT, padx=(12, 0))
        buttons = tk.Frame(support_frame, bg="white")
        buttons.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        buttons.columnconfigure((0, 1), weight=1)
        self.action_button(buttons, "START OCR TASK", "#7b47d8", self.start_ocr_task).grid(row=0, column=0, sticky="ew", padx=(0, 6))
        self.action_button(buttons, "PREPARE ENV", "#4a647a", lambda: self.start_setup_task("prepare", "Prepare env")).grid(row=0, column=1, sticky="ew")
        misc = tk.Frame(support_frame, bg="white")
        misc.grid(row=4, column=0, sticky="ew", pady=(8, 0))
        misc.columnconfigure((0, 1), weight=1)
        self.action_button(misc, "OPEN DOCS", "#8c5a12", lambda: self.start_setup_task("docs", "Open docs")).grid(row=0, column=0, sticky="ew", padx=(0, 6))
        self.action_button(misc, "BUILD CONTEXT", "#8c5a12", self.start_context_task).grid(row=0, column=1, sticky="ew")

        backup_frame = self.section(self.left_content, "4. BACKUP NOW", "Sao luu checkpoint / excel / processed vao backup\\operator_snapshots.", "#c36c12")
        tk.Entry(backup_frame, textvariable=self.var_backup_note, font=("Segoe UI", 10)).grid(row=2, column=0, sticky="ew")
        mode_frame = tk.Frame(backup_frame, bg="white")
        mode_frame.grid(row=3, column=0, sticky="w", pady=(8, 0))
        tk.Radiobutton(mode_frame, text="Full state | Toan bo", variable=self.var_backup_mode, value="full", bg="white").pack(side=LEFT)
        tk.Radiobutton(mode_frame, text="Excel only | Chi Excel", variable=self.var_backup_mode, value="excel_only", bg="white").pack(side=LEFT, padx=(12, 0))
        self.action_button(backup_frame, "BACKUP NOW", "#c36c12", self.start_backup_task).grid(row=4, column=0, sticky="ew", pady=(10, 0))

        self.status_card = tk.Frame(right, bg="#dcecf9", highlightbackground="#a0c7e6", highlightthickness=1)
        self.status_card.pack(fill=X, pady=(0, 8))
        tk.Label(self.status_card, textvariable=self.var_runtime, justify=LEFT, font=("Segoe UI", 10), bg="#dcecf9", fg="#12476d", padx=12, pady=10).pack(fill=X)

        runtime_actions = tk.Frame(right, bg="white", highlightbackground="#d0d7de", highlightthickness=1)
        runtime_actions.pack(fill=X, pady=(0, 8))
        runtime_actions.columnconfigure((0, 1, 2), weight=1)
        self.action_button(runtime_actions, "STOP RUNTIME", "#d63a2f", self.stop_runtime_only).grid(row=0, column=0, sticky="ew", padx=8, pady=8)
        self.action_button(runtime_actions, "FORCE CLEAN RUNTIME", "#7f1d1d", self.force_clean_runtime_ui).grid(row=0, column=1, sticky="ew", padx=8, pady=8)
        self.action_button(runtime_actions, "REFRESH STATUS", "#0f7d63", self.refresh_runtime_status).grid(row=0, column=2, sticky="ew", padx=8, pady=8)

        task_wrap = tk.Frame(right, bg="white", highlightbackground="#d0d7de", highlightthickness=1)
        task_wrap.pack(fill=BOTH, expand=True)
        tk.Label(task_wrap, text="SESSION TASKS | Tac vu da bam trong phien nay", font=("Segoe UI", 11, "bold"), bg="white").pack(anchor="w", padx=10, pady=(10, 6))

        task_buttons = tk.Frame(task_wrap, bg="white")
        task_buttons.pack(fill=X, padx=10)
        self.action_button(task_buttons, "STOP SELECTED TASK", "#d63a2f", self.stop_selected_task).pack(side=LEFT)
        self.action_button(task_buttons, "CLEAR FINISHED", "#4a647a", self.clear_finished_tasks).pack(side=LEFT, padx=(8, 0))

        columns = ("task", "title", "status", "pid")
        self.tree = ttk.Treeview(task_wrap, columns=columns, show="headings", height=10)
        for key, title, width in (("task", "Task", 120), ("title", "Flow", 240), ("status", "Status", 110), ("pid", "PID", 90)):
            self.tree.heading(key, text=title)
            self.tree.column(key, width=width, anchor="w")
        self.tree.pack(fill=X, padx=10, pady=(8, 8))
        self.tree.bind("<<TreeviewSelect>>", self.on_task_selected)

        tk.Label(task_wrap, text="LOG | Nhat ky task duoc chon", font=("Segoe UI", 11, "bold"), bg="white").pack(anchor="w", padx=10)
        log_frame = tk.Frame(task_wrap, bg="white")
        log_frame.pack(fill=BOTH, expand=True, padx=10, pady=(8, 10))
        log_frame.rowconfigure(0, weight=1)
        log_frame.columnconfigure(0, weight=1)
        self.log_box = tk.Text(log_frame, height=18, wrap="none", bg="#0d1726", fg="#e5edf6", font=("Consolas", 10))
        log_scroll_y = ttk.Scrollbar(log_frame, orient=VERTICAL, command=self.log_box.yview)
        log_scroll_x = ttk.Scrollbar(log_frame, orient="horizontal", command=self.log_box.xview)
        self.log_box.configure(yscrollcommand=log_scroll_y.set, xscrollcommand=log_scroll_x.set)
        self.log_box.grid(row=0, column=0, sticky="nsew")
        log_scroll_y.grid(row=0, column=1, sticky="ns")
        log_scroll_x.grid(row=1, column=0, sticky="ew")
        self.log_box.configure(state="disabled")

        self.var_runtime.set(self.runtime_summary())
        self.refresh_shared_warning()
        self.root.after(80, self.set_default_pane_ratio)

    def set_default_pane_ratio(self) -> None:
        try:
            total_width = max(self.root.winfo_width() - 32, 1100)
            left_width = int(total_width * 0.62)
            self.main_pane.sash_place(0, left_width, 0)
        except Exception:
            pass

    def toggle_excel_help(self) -> None:
        expanded = not self.excel_help_expanded.get()
        self.excel_help_expanded.set(expanded)
        if expanded:
            self.excel_help_panel.pack(fill=X, padx=0, pady=(0, 8))
            self.btn_excel_help.configure(text="Hide details [-]")
        else:
            self.excel_help_panel.pack_forget()
            self.btn_excel_help.configure(text="Show details [+]")

    def toggle_after_excel_help(self) -> None:
        expanded = not self.after_excel_help_expanded.get()
        self.after_excel_help_expanded.set(expanded)
        if expanded:
            self.after_excel_help_panel.pack(fill=X, padx=0, pady=(0, 8))
            self.btn_after_excel_help.configure(text="Hide details [-]")
        else:
            self.after_excel_help_panel.pack_forget()
            self.btn_after_excel_help.configure(text="Show details [+]")

    def bind_mousewheel(self, widget) -> None:
        def _on_mousewheel(event):
            delta = getattr(event, "delta", 0)
            if delta:
                step = -1 * int(delta / 120) if delta else 0
                self.left_canvas.yview_scroll(step, "units")
            elif getattr(event, "num", None) == 4:
                self.left_canvas.yview_scroll(-1, "units")
            elif getattr(event, "num", None) == 5:
                self.left_canvas.yview_scroll(1, "units")
            return "break"

        widget.bind_all("<MouseWheel>", _on_mousewheel)
        widget.bind_all("<Button-4>", _on_mousewheel)
        widget.bind_all("<Button-5>", _on_mousewheel)

    def refresh_shared_warning(self) -> None:
        runner_pid = read_lock_pid(RUNNER_LOCK_PATH)
        runner_payload = read_lock_payload(RUNNER_LOCK_PATH)
        if runner_pid == -1:
            machine = str(runner_payload.get("machine", "") or "another machine")
            user = str(runner_payload.get("user", "") or "").strip()
            message = (
                "Cannot start main flow now | Khong the khoi chay luc nay: "
                f"may khac dang giu runner lock: {machine}"
                + (f" / {user}" if user else "")
                + ". Chi nen xem log, backup, hoac OCR rieng."
            )
            bg = "#fff1f2"
            border = "#ef4444"
            fg = "#991b1b"
        elif runner_pid > 0:
            message = (
                "Local runtime is active | Runtime tren may nay dang chay. "
                "Khong nen bam START MAIN FLOW / RUN WATCH lan nua cho den khi task hien tai dung."
            )
            bg = "#fff7ed"
            border = "#f97316"
            fg = "#9a3412"
        else:
            message = (
                "Safe to start | Co the khoi chay: hien khong thay runner lock dang hoat dong. "
                "Neu day la thu muc dung chung, van chi nen co 1 may chay MAIN FLOW tai 1 thoi diem."
            )
            bg = "#ecfdf5"
            border = "#10b981"
            fg = "#065f46"
        self.var_shared_status.set(message)
        self.shared_warning.configure(bg=bg, highlightbackground=border)
        self.shared_warning_label.configure(bg=bg, fg=fg)

    def section(self, parent, title: str, hint: str, color: str) -> tk.Frame:
        card = tk.Frame(parent, bg="white", highlightbackground="#d0d7de", highlightthickness=1)
        card.pack(fill=X, pady=(0, 10))
        tk.Frame(card, bg=color, height=8).pack(fill=X)
        body = tk.Frame(card, bg="white", padx=12, pady=12)
        body.pack(fill=X)
        tk.Label(body, text=title, font=("Segoe UI", 12, "bold"), bg="white").grid(row=0, column=0, sticky="w")
        tk.Label(body, text=hint, font=("Segoe UI", 9), fg="#5f7286", bg="white", wraplength=380, justify=LEFT).grid(row=1, column=0, sticky="w", pady=(4, 10))
        body.columnconfigure(0, weight=1)
        return body

    def combo(self, parent, variable: tk.StringVar, options, row: int) -> None:
        values = [label for _value, label in options]
        value_to_label = {value: label for value, label in options}
        label_to_value = {label: value for value, label in options}
        combo = ttk.Combobox(parent, values=values, state="readonly", font=("Segoe UI", 10))
        combo.grid(row=row + 2, column=0, sticky="ew")
        combo.set(value_to_label[variable.get()])

        def on_select(_event):
            variable.set(label_to_value[combo.get()])

        combo.bind("<<ComboboxSelected>>", on_select)

    def grid_labeled_combo(self, parent, label: str, variable: tk.StringVar, options, row: int, column: int, colspan: int = 1) -> None:
        holder = tk.Frame(parent, bg="white")
        holder.grid(row=row + 2, column=column, columnspan=colspan, sticky="ew", pady=(4, 0), padx=(0 if column == 0 else 8, 0))
        tk.Label(holder, text=label, font=("Segoe UI", 9), bg="white", fg="#43576b").pack(anchor="w")
        if options and isinstance(options[0], tuple):
            values = [item[1] for item in options]
            label_to_value = {item[1]: item[0] for item in options}
            value_to_label = {item[0]: item[1] for item in options}
            combo = ttk.Combobox(holder, values=values, state="readonly", font=("Segoe UI", 10))
            combo.set(value_to_label[variable.get()])
            combo.bind("<<ComboboxSelected>>", lambda _e: variable.set(label_to_value[combo.get()]))
        else:
            combo = ttk.Combobox(holder, values=list(options), state="readonly", textvariable=variable, font=("Segoe UI", 10))
        combo.pack(fill=X, pady=(4, 0))
        parent.columnconfigure(column, weight=1)

    def action_button(self, parent, text: str, color: str, command) -> tk.Button:
        return tk.Button(parent, text=text, command=command, bg=color, fg="white", activebackground=color, activeforeground="white", relief="flat", font=("Segoe UI", 10, "bold"), padx=10, pady=8)

    def entry_with_browse(self, parent, variable: tk.StringVar, browse_command, row: int = 0) -> None:
        holder = tk.Frame(parent, bg="white")
        holder.grid(row=row + 2, column=0, sticky="ew")
        holder.columnconfigure(0, weight=1)
        tk.Entry(holder, textvariable=variable, font=("Segoe UI", 10)).grid(row=0, column=0, sticky="ew")
        tk.Button(holder, text="Browse", command=browse_command, font=("Segoe UI", 9)).grid(row=0, column=1, padx=(8, 0))

    def claim_gui_lock(self) -> None:
        existing = safe_read_json(GUI_LOCK_PATH)
        old_pid = int(existing.get("pid", 0) or 0) if existing else 0
        if old_pid > 0 and old_pid != os.getpid() and process_alive(old_pid):
            messagebox.showinfo("Control Center", f"Control Center dang mo san (PID {old_pid}). Dong cua so cu truoc khi mo them.")
            self.root.after(100, self.root.destroy)
            return
        GUI_LOCK_PATH.write_text(json.dumps({"pid": os.getpid(), "opened_at": datetime.now().isoformat(timespec="seconds")}, indent=2), encoding="utf-8")

    def append_task_line(self, task_id: str, line: str) -> None:
        self.queue.put(("log", task_id, line))

    def set_task_status(self, task_id: str, status: str) -> None:
        self.queue.put(("status", task_id, status))

    def create_task(self, title: str, action: str) -> TaskRecord:
        task_id = f"T{datetime.now().strftime('%H%M%S')}-{uuid.uuid4().hex[:4].upper()}"
        record = TaskRecord(task_id=task_id, title=title, action=action, log_path=TASK_LOG_DIR / f"{task_id}.log")
        record.append(f"[{task_id}] queued")
        self.tasks[task_id] = record
        self.task_order.insert(0, task_id)
        self.refresh_task_tree()
        self.select_task(task_id)
        return record

    def start_setup_task(self, action: str, title: str) -> None:
        runner_pid = read_lock_pid(RUNNER_LOCK_PATH)
        if action == "run" and runner_pid:
            messagebox.showwarning("Runtime active", "Runtime chinh dang chay. Bam STOP RUNTIME hoac FORCE CLEAN RUNTIME truoc khi chay lai.")
            return
        if action == "run-watch" and runner_pid:
            messagebox.showwarning("Runtime active", "Runtime chinh dang chay. Khong mo them run-watch luc nay.")
            return

        record = self.create_task(title, action)
        env = build_runtime_env(self.var_excel_mode.get(), self.var_date_days.get(), self.var_after_excel.get(), self.var_output_dir.get())
        if action not in {"run", "run-watch"}:
            env["STC_POPUP_MODE"] = "log_only"
        args = launch_args_for_action(action, self.var_context_preset.get(), self.var_ocr_input.get().strip(), self.var_ocr_group.get(), self.var_ocr_resume.get())
        cmd_line = " ".join(quote_cmd_part(part) for part in args)
        record.append("> cmd /c " + cmd_line)

        def worker() -> None:
            record.status = "RUNNING"
            self.refresh_task_tree()
            try:
                creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
                proc = subprocess.Popen(
                    ["cmd.exe", "/c", *args],
                    cwd=str(ROOT_DIR),
                    env=env,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    creationflags=creationflags,
                )
                record.process = proc
                record.pid = proc.pid
                self.queue.put(("refresh", record.task_id, ""))
                assert proc.stdout is not None
                for line in proc.stdout:
                    self.append_task_line(record.task_id, line.rstrip())
                returncode = proc.wait()
                self.set_task_status(record.task_id, "DONE" if returncode == 0 else "ERROR")
            except Exception as exc:
                self.append_task_line(record.task_id, f"[error] {exc}")
                self.set_task_status(record.task_id, "ERROR")

        record.background_thread = threading.Thread(target=worker, daemon=True)
        record.background_thread.start()

    def start_main_flow(self) -> None:
        action = self.var_run_mode.get()
        title = "Run hidden" if action == "run" else "Run watch"
        self.start_setup_task(action, title)

    def start_ocr_task(self) -> None:
        action = self.var_ocr_mode.get()
        if action == "ocr-scan" and not self.var_ocr_input.get().strip():
            messagebox.showwarning("OCR input missing", "Chon folder OCR input truoc khi quet PDF.")
            return
        title_map = {"ocr-core": "OCR core", "ocr-advanced": "OCR advanced", "ocr-scan": "OCR scan"}
        self.start_setup_task(action, title_map[action])

    def start_context_task(self) -> None:
        self.start_setup_task("context", "Build context")

    def start_backup_task(self) -> None:
        record = self.create_task("Backup Excel" if self.var_backup_mode.get() == "excel_only" else "Backup Full", "backup")

        def worker() -> None:
            try:
                record.status = "RUNNING"
                self.queue.put(("refresh", record.task_id, ""))
                exit_code = build_backup(self.var_backup_note.get(), self.var_backup_mode.get() == "excel_only", lambda line: self.append_task_line(record.task_id, line))
                self.set_task_status(record.task_id, "DONE" if exit_code == 0 else "ERROR")
            except Exception as exc:
                self.append_task_line(record.task_id, f"[error] {exc}")
                self.set_task_status(record.task_id, "ERROR")

        record.background_thread = threading.Thread(target=worker, daemon=True)
        record.background_thread.start()

    def stop_selected_task(self) -> None:
        record = self.current_task()
        if not record:
            return
        if record.process and record.process.poll() is None:
            windows_tree_kill(record.process.pid)
            record.append(f"[killed] pid={record.process.pid}")
        record.status = "STOPPED"
        self.refresh_task_tree()
        self.show_task_log(record.task_id)

    def clear_finished_tasks(self) -> None:
        keep: dict[str, TaskRecord] = {}
        order: list[str] = []
        for task_id in self.task_order:
            record = self.tasks[task_id]
            if record.status in {"RUNNING", "QUEUED"}:
                keep[task_id] = record
                order.append(task_id)
            else:
                try:
                    if record.log_path.exists():
                        record.log_path.unlink()
                except Exception:
                    pass
        self.tasks = keep
        self.task_order = order
        self.selected_task_id = None
        self.refresh_task_tree()
        self.show_log_text("No task selected.")

    def stop_runtime_only(self) -> None:
        runner_pid = read_lock_pid(RUNNER_LOCK_PATH)
        monitor_pid = read_lock_pid(MONITOR_LOCK_PATH)
        for pid in (monitor_pid, runner_pid):
            windows_tree_kill(pid)
        for lock_path in (RUNNER_LOCK_PATH, MONITOR_LOCK_PATH):
            try:
                if lock_path.exists():
                    lock_path.unlink()
            except Exception:
                pass
        self.refresh_runtime_status()

    def force_clean_runtime_ui(self) -> None:
        killed, failed = force_clean_project_runtime()
        summary = [
            "FORCE CLEAN complete.",
            "Killed PIDs: " + (", ".join(str(pid) for pid in killed) if killed else "none"),
            "Issues: " + (" | ".join(failed) if failed else "none"),
        ]
        self.show_log_text("\n".join(summary))
        self.refresh_runtime_status()

    def refresh_task_tree(self) -> None:
        current = self.selected_task_id
        for item in self.tree.get_children():
            self.tree.delete(item)
        for task_id in self.task_order:
            record = self.tasks[task_id]
            self.tree.insert("", END, iid=task_id, values=(record.task_id, record.title, record.status, str(record.pid or "")))
        if current and current in self.tasks:
            self.tree.selection_set(current)

    def current_task(self) -> TaskRecord | None:
        if self.selected_task_id and self.selected_task_id in self.tasks:
            return self.tasks[self.selected_task_id]
        return None

    def on_task_selected(self, _event=None) -> None:
        selected = self.tree.selection()
        self.selected_task_id = selected[0] if selected else None
        if self.selected_task_id:
            self.show_task_log(self.selected_task_id)

    def select_task(self, task_id: str) -> None:
        self.selected_task_id = task_id
        if task_id in self.tree.get_children():
            self.tree.selection_set(task_id)
            self.tree.focus(task_id)
        self.show_task_log(task_id)

    def show_task_log(self, task_id: str) -> None:
        record = self.tasks.get(task_id)
        if not record:
            self.show_log_text("No task selected.")
            return
        self.show_log_text("\n".join(record.lines) if record.lines else "No log yet.")

    def show_log_text(self, text: str) -> None:
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", END)
        self.log_box.insert("1.0", text)
        self.log_box.configure(state="disabled")

    def process_queue(self) -> None:
        needs_tree_refresh = False
        needs_log_refresh = False
        while True:
            try:
                kind, task_id, payload = self.queue.get_nowait()
            except queue.Empty:
                break
            record = self.tasks.get(task_id)
            if not record:
                continue
            if kind == "log":
                record.append(payload)
                if self.selected_task_id == task_id:
                    needs_log_refresh = True
            elif kind == "status":
                record.status = payload
                needs_tree_refresh = True
                if self.selected_task_id == task_id:
                    needs_log_refresh = True
            elif kind == "refresh":
                needs_tree_refresh = True
        if needs_tree_refresh:
            self.refresh_task_tree()
        if needs_log_refresh and self.selected_task_id:
            self.show_task_log(self.selected_task_id)
        self.root.after(500, self.process_queue)

    def runtime_summary(self) -> str:
        runner_pid = read_lock_pid(RUNNER_LOCK_PATH)
        monitor_pid = read_lock_pid(MONITOR_LOCK_PATH)
        runner_payload = read_lock_payload(RUNNER_LOCK_PATH)
        monitor_payload = read_lock_payload(MONITOR_LOCK_PATH)
        progress = safe_read_json(PROGRESS_STATE_PATH)
        stage = str(progress.get("stage", "") or "").strip()
        summary = str(progress.get("summary", "") or "").strip()
        current = str(progress.get("current", "") or "").strip()
        total = str(progress.get("total", "") or "").strip()
        record_id = str(progress.get("record_id", "") or "").strip()
        symbol = str(progress.get("symbol", "") or "").strip()
        updated = str(progress.get("updated_iso", "") or "").strip()
        if runner_pid == -1:
            runtime_text = "LOCKED BY ANOTHER MACHINE"
        else:
            runtime_text = "active pid=" + str(runner_pid) if runner_pid > 0 else ".venv ready" if (ROOT_DIR / ".venv" / "Scripts" / "python.exe").exists() else ".venv missing"
        if monitor_pid == -1:
            monitor_text = "another-machine lock"
        else:
            monitor_text = "disabled/none" if not monitor_pid else "pid=" + str(monitor_pid)
        parts = [
            f"Runtime: {runtime_text}",
            f"Monitor: {monitor_text}",
            f"Config: {'ready' if CONFIG_PATH.exists() else 'missing'}",
            f"Checkpoint: {'found' if CHECKPOINT_PATH.exists() else 'none'}",
        ]
        if runner_pid == -1:
            parts.append(
                "Shared-folder warning: runner lock belongs to "
                + (str(runner_payload.get("machine", "") or "another machine"))
                + (f" / {runner_payload.get('user', '')}" if runner_payload.get("user") else "")
            )
        if monitor_pid == -1:
            parts.append(
                "Monitor lock belongs to "
                + (str(monitor_payload.get("machine", "") or "another machine"))
                + (f" / {monitor_payload.get('user', '')}" if monitor_payload.get("user") else "")
            )
        live_bits = [bit for bit in (stage, summary, f"{current}/{total}" if current and total else "", record_id, symbol, updated) if bit]
        if live_bits:
            parts.append("Live: " + " | ".join(live_bits))
        return "\n".join(parts)

    def schedule_runtime_refresh(self) -> None:
        if self.runtime_timer_scheduled:
            return
        self.runtime_timer_scheduled = True
        self.root.after(2500, self.refresh_runtime_status)

    def refresh_runtime_status(self) -> None:
        self.runtime_timer_scheduled = False
        self.var_runtime.set(self.runtime_summary())
        self.refresh_shared_warning()
        self.schedule_runtime_refresh()

    def pick_output_dir(self) -> None:
        selected = filedialog.askdirectory(initialdir=self.var_output_dir.get() or str(ROOT_DIR))
        if selected:
            self.var_output_dir.set(selected)

    def pick_ocr_input(self) -> None:
        selected = filedialog.askdirectory(initialdir=self.var_ocr_input.get() or str(ROOT_DIR))
        if selected:
            self.var_ocr_input.set(selected)

    def on_enter(self, _event=None) -> str:
        self.start_main_flow()
        return "break"

    def on_close(self) -> None:
        try:
            existing = safe_read_json(GUI_LOCK_PATH)
            if int(existing.get("pid", 0) or 0) == os.getpid() and GUI_LOCK_PATH.exists():
                GUI_LOCK_PATH.unlink()
        except Exception:
            pass
        self.root.destroy()

    def run(self) -> None:
        self.root.mainloop()


def main() -> int:
    app = ControlCenterApp()
    app.run()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
