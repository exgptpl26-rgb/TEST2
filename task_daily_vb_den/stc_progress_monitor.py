"""Passive Tkinter mini monitor for detached STC task progress."""

import argparse
import atexit
import json
import os
import re
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

import tkinter as tk
from tkinter import ttk


def set_passive_window_style(root: tk.Misc) -> None:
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


def repair_text(raw: object) -> str:
    text = str(raw or "")
    markers = ("Ã", "Â", "â", "Ä", "á»", "Æ")
    if not any(marker in text for marker in markers):
        return text
    for enc in ("latin1", "cp1252"):
        try:
            fixed = text.encode(enc, errors="strict").decode("utf-8", errors="strict")
        except Exception:
            continue
        if fixed and sum(marker in fixed for marker in markers) < sum(marker in text for marker in markers):
            return fixed
    return text


def short_text(text: object, limit: int = 120) -> str:
    clean = repair_text(text).replace("\r", " ").replace("\n", " ").strip()
    clean = re.sub(r"\s+", " ", clean)
    if len(clean) <= limit:
        return clean
    return clean[: max(0, limit - 3)].rstrip() + "..."


def derive_headless_signal(
    *,
    stage: str,
    summary: str,
    detail: str,
    symbol: str,
    retry_label: str,
    last_issue: str,
) -> str:
    blob = " | ".join(
        part for part in (stage, summary, detail, symbol, retry_label, last_issue) if str(part or "").strip()
    ).lower()
    if "portal shell ready" in blob or "dang truy cap portal" in blob or "dang nhap" in blob:
        return "LOGIN"
    if "mo menu" in blob or "portal menu" in blob or "van ban den" in blob:
        return "MENU"
    if "so den" in blob and "query=" in blob:
        return "SEARCH so_den"
    if "so ky hieu" in blob and "query=" in blob:
        return "SEARCH symbol"
    if "popup match ok" in blob or "popupready" in blob or "popupguard" in blob:
        return "POPUP ready"
    if "downloadplan" in blob or "tai file" in blob:
        return "DOWNLOAD"
    if retry_label and retry_label != "-":
        return f"RETRY {retry_label}"
    if "quet du lieu" in blob or "trang" in blob or "extract" in blob:
        return "SCRAPE"
    if "xuat file excel" in blob or "excelexport" in blob or "report export" in blob:
        return "EXPORT"
    if "hoan tat" in blob or "task finished" in blob or "done" in blob:
        return "DONE"
    return stage.upper() if stage else "RUNNING"


def bilingual_label(vn: str, en: str) -> str:
    return f"{vn} / {en}"


def _basename_from_text(raw: object) -> str:
    text = repair_text(raw).strip().strip("'\"")
    if not text:
        return ""
    text = text.split(" | ", 1)[0].strip()
    if not text:
        return ""
    try:
        return Path(text).name or text
    except Exception:
        return text


def _clip_after_marker(text: str, marker: str) -> str:
    idx = text.lower().find(marker.lower())
    if idx < 0:
        return ""
    return text[idx + len(marker) :].strip()


def read_json_file(path: Path) -> dict:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}


def tail_lines(path: Path, max_bytes: int = 180_000, limit: int = 240) -> list[str]:
    if not path.exists():
        return []
    try:
        with path.open("rb") as handle:
            handle.seek(0, os.SEEK_END)
            size = handle.tell()
            read_size = min(size, max_bytes)
            handle.seek(max(0, size - read_size), os.SEEK_SET)
            blob = handle.read().decode("utf-8", errors="replace")
        return blob.splitlines()[-limit:]
    except Exception:
        return []


def parse_timestamp(line: str) -> str:
    match = re.match(r"^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2})", line or "")
    return match.group(1) if match else ""


def parse_metric_int(raw: object) -> int | None:
    match = re.search(r"\d+", str(raw or ""))
    return int(match.group(0)) if match else None


def parse_progress_metrics(*parts: object) -> dict:
    text = " | ".join(repair_text(part) for part in parts if str(part or "").strip())
    text = text.replace("\r", " ").replace("\n", " | ")
    text = re.sub(r"\s+", " ", text).strip()
    if not text:
        return {}

    def grab(pattern: str) -> str:
        match = re.search(pattern, text, re.IGNORECASE)
        return match.group(1).strip() if match else ""

    page_raw = grab(r"Page:\s*([^|]+)")
    page_current = None
    page_total_text = ""
    if page_raw:
        page_parts = [part.strip() for part in page_raw.split("/", 1)]
        page_current = parse_metric_int(page_parts[0]) if page_parts else None
        page_total_text = page_parts[1] if len(page_parts) > 1 else ""

    return {
        "portal_total_text": grab(r"Portal total:\s*([^|]+)"),
        "portal_current": parse_metric_int(grab(r"Current:\s*([^|]+)")),
        "page_current": page_current,
        "page_total_text": page_total_text,
        "keep_count": parse_metric_int(grab(r"Keep:\s*([^|]+)")),
        "skip_count": parse_metric_int(grab(r"Skip:\s*([^|]+)")),
        "eta_text": grab(r"ETA:\s*([^|]+)"),
        "ping_text": grab(r"Ping:\s*([^|]+)"),
    }


def parse_download_progress(*parts: object) -> tuple[int | None, int | None]:
    text = " | ".join(repair_text(part) for part in parts if str(part or "").strip())
    text = text.replace("\r", " ").replace("\n", " | ")
    text = re.sub(r"\s+", " ", text).strip()
    if not text:
        return None, None
    match = re.search(r"\bDownload\s+(\d+)\s*/\s*(\d+)\b", text, re.IGNORECASE)
    if not match:
        return None, None
    try:
        return int(match.group(1)), int(match.group(2))
    except Exception:
        return None, None


def parse_log_state(log_path: Path) -> dict:
    lines = tail_lines(log_path)
    if not lines:
        return {}

    start_idx = 0
    for idx, line in enumerate(lines):
        if "[Session] Start" in line:
            start_idx = idx
    session_lines = lines[start_idx:] if start_idx < len(lines) else lines

    state = {
        "phase": "",
        "detail": "",
        "last_timestamp": "",
        "retry_label": "",
        "latency": "",
        "scrape_page": None,
        "page_found_rows": None,
        "download_current": None,
        "download_total": None,
        "warning_count": 0,
        "quarantine_count": 0,
        "success_count": 0,
        "last_result": "",
        "last_output": "",
        "last_issue": "",
    }

    for line in session_lines:
        if "QUARANTINE:" in line:
            state["quarantine_count"] += 1
        if "[WARNING]" in line or " - WARNING -" in line:
            state["warning_count"] += 1
        if "OK:" in line or "RESTORED:" in line:
            state["success_count"] += 1

    for line in reversed(session_lines):
        text = repair_text(line)
        if not state["last_timestamp"]:
            state["last_timestamp"] = parse_timestamp(text)
        if not state["detail"]:
            parts = text.split(" - ", 3)
            state["detail"] = short_text(parts[-1] if parts else text, 180)

        if not state["last_result"]:
            if "[SUCCESS] [STC Notify] OK:" in text:
                payload = _clip_after_marker(text, "OK:")
                state["last_result"] = "Download OK"
                state["last_output"] = _basename_from_text(payload) or short_text(payload, 72)
            elif "[SUCCESS] [STC Notify] REUSED:" in text:
                payload = _clip_after_marker(text, "REUSED:")
                state["last_result"] = "Reused existing file"
                state["last_output"] = _basename_from_text(payload) or short_text(payload, 72)
            elif "[SUCCESS] [STC Notify] RESTORED:" in text:
                payload = _clip_after_marker(text, "RESTORED:")
                state["last_result"] = "Restored from quarantine"
                state["last_output"] = _basename_from_text(payload) or short_text(payload, 72)
            elif "[ExcelExport] writer saved path=" in text:
                payload = _clip_after_marker(text, "path=")
                state["last_result"] = "Excel saved"
                state["last_output"] = _basename_from_text(payload) or short_text(payload, 72)
            elif "[ExcelExport] formatting saved path=" in text:
                payload = _clip_after_marker(text, "path=")
                state["last_result"] = "Excel formatted"
                state["last_output"] = _basename_from_text(payload) or short_text(payload, 72)
            elif "[ExcelExport] report export start path=" in text:
                payload = _clip_after_marker(text, "path=")
                state["last_result"] = "Report exporting"
                state["last_output"] = _basename_from_text(payload) or short_text(payload, 72)
            elif "[SUCCESS] [STC Notify] Xuất file Excel thành công:" in text:
                payload = _clip_after_marker(text, "thành công:")
                state["last_result"] = "Excel saved"
                state["last_output"] = _basename_from_text(payload) or short_text(payload, 72)
            elif "[WARNING] [STC Notify] QUARANTINE:" in text:
                payload = _clip_after_marker(text, "QUARANTINE:")
                state["last_result"] = "Quarantine"
                state["last_output"] = short_text(payload, 72)

        if not state["last_issue"]:
            if "[SkipContinue]" in text:
                issue = _clip_after_marker(text, "error=") or _clip_after_marker(text, "[SkipContinue]")
                state["last_issue"] = short_text(issue or text, 96)
            elif "strict master-tab lookup miss for record=" in text:
                state["last_issue"] = short_text("Lookup miss: " + _clip_after_marker(text, "record="), 96)
            elif "portal_inbox_recovery_failed" in text.lower():
                state["last_issue"] = short_text(text, 96)
            elif "Traceback" in text or "STOP ALL" in text or "Hard stop" in text:
                state["last_issue"] = short_text(text, 96)

        if not state["retry_label"]:
            retry_match = re.search(r"\[Retry\s+(\d+/\d+)\]", text, re.IGNORECASE)
            if retry_match:
                state["retry_label"] = retry_match.group(1)

        if not state["latency"]:
            latency_match = re.search(r"web_latency\(avg=([0-9.]+)s,p75=([0-9.]+)s\)", text)
            if latency_match:
                state["latency"] = f"avg {latency_match.group(1)}s | p75 {latency_match.group(2)}s"

        if state["scrape_page"] is None:
            page_match = re.search(r"trang\s+(\d+)", text, re.IGNORECASE)
            if page_match:
                state["scrape_page"] = int(page_match.group(1))

        if state["page_found_rows"] is None:
            found_match = re.search(r"tim thay\s+(\d+)\s+tac vu", text.lower())
            if found_match:
                state["page_found_rows"] = int(found_match.group(1))

        if state["download_current"] is None:
            progress_match = re.search(r"\[(\d+)/(\d+)\]", text)
            if progress_match and "Retry" not in text:
                state["download_current"] = int(progress_match.group(1))
                state["download_total"] = int(progress_match.group(2))

        if not state["phase"]:
            lowered = text.lower()
            if "bat dau tien trinh tai file" in lowered or "[1/" in lowered or "quarantine:" in lowered:
                state["phase"] = "Downloading"
            elif "cao du lieu" in lowered or "resolveframe" in lowered or "dang quet trang" in lowered:
                state["phase"] = "Scraping"
            elif "dang mo menu" in lowered or "portalreadywait" in lowered:
                state["phase"] = "Navigate"
            elif "dang truy cap portal" in lowered or "dang nhap" in lowered or "[login]" in lowered:
                state["phase"] = "Login"
            elif "xuat file excel" in lowered or "report export done" in lowered:
                state["phase"] = "Exporting"

        if (
            state["phase"]
            and state["detail"]
            and state["last_timestamp"]
            and state["download_current"] is not None
            and state["retry_label"]
            and state["latency"]
            and state["last_result"]
            and state["last_issue"]
        ):
            break

    return state


def pretty_stage(raw: object) -> str:
    stage = str(raw or "").strip()
    mapping = {
        "Scraping": "Scrape",
        "Downloading": "Download",
        "Exporting": "Export",
        "Login": "Login",
        "Navigate": "Navigate",
        "Done": "Done",
        "FatalError": "Alert",
        "StopRequested": "Stop requested",
        "BrowserClosed": "Browser closed",
        "TransientError": "Transient error",
    }
    return mapping.get(stage, stage or "Idle")


def pid_alive(pid: int) -> bool:
    if pid <= 0:
        return False
    if os.name == "nt":
        try:
            import ctypes

            PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
            STILL_ACTIVE = 259
            kernel32 = ctypes.windll.kernel32
            handle = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, int(pid))
            if not handle:
                return False
            try:
                exit_code = ctypes.c_ulong()
                if not kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)):
                    return False
                return int(exit_code.value) == STILL_ACTIVE
            finally:
                kernel32.CloseHandle(handle)
        except Exception:
            pass
    try:
        os.kill(pid, 0)
    except PermissionError:
        return True
    except OSError:
        return False
    return True


def local_machine_identity() -> dict[str, str]:
    return {
        "machine": str(os.environ.get("COMPUTERNAME", "") or platform.node() or "").strip(),
        "user": str(os.environ.get("USERNAME", "") or "").strip(),
    }


def lock_belongs_to_local_machine(payload: dict | None) -> bool:
    payload = payload or {}
    lock_machine = str(payload.get("machine", "") or "").strip().lower()
    local_machine = str(local_machine_identity().get("machine", "") or "").strip().lower()
    if not lock_machine or not local_machine:
        return True
    return lock_machine == local_machine


def claim_lock(lock_path: Path) -> bool:
    identity = local_machine_identity()
    payload = json.dumps(
        {
            "pid": os.getpid(),
            "started_at": datetime.now().isoformat(timespec="seconds"),
            "machine": identity["machine"],
            "user": identity["user"],
        },
        indent=2,
    )
    try:
        lock_path.parent.mkdir(parents=True, exist_ok=True)
    except Exception:
        return False

    for _attempt in range(2):
        try:
            fd = os.open(str(lock_path), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            with os.fdopen(fd, "w", encoding="utf-8") as handle:
                handle.write(payload)
            return True
        except FileExistsError:
            existing = read_json_file(lock_path)
            if not lock_belongs_to_local_machine(existing):
                return False
            old_pid = int(existing.get("pid", 0) or 0)
            if old_pid and pid_alive(old_pid):
                return False
            try:
                lock_path.unlink(missing_ok=True)
            except Exception:
                return False
        except Exception:
            return False
    return False


def release_lock(lock_path: Path) -> None:
    try:
        current = read_json_file(lock_path)
        if not lock_belongs_to_local_machine(current):
            return
        if int(current.get("pid", 0) or 0) == os.getpid():
            lock_path.unlink(missing_ok=True)
    except Exception:
        pass


def task_running(script_name: str) -> bool:
    command = (
        "$matches = Get-CimInstance Win32_Process | Where-Object { "
        "($_.Name -like 'python*' -or $_.Name -like 'py*') -and "
        f"$_.CommandLine -like '*{script_name}*' "
        "}; ($matches | Measure-Object).Count"
    )
    try:
        completed = subprocess.run(
            ["powershell", "-NoProfile", "-Command", command],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            timeout=6,
        )
        count = int((completed.stdout or "0").strip() or "0")
        return count > 0
    except Exception:
        return False


def kill_sibling_monitors(*, workdir: str, lock_arg: str, keep_pid: int) -> None:
    if os.name != "nt":
        return
    escaped_workdir = str(workdir or "").replace("\\", "\\\\").replace("'", "''")
    escaped_lock = str(lock_arg or "").replace("\\", "\\\\").replace("'", "''")
    command = (
        "$matches = Get-CimInstance Win32_Process -ErrorAction SilentlyContinue | Where-Object { "
        "($_.Name -like 'python*' -or $_.Name -like 'py*') -and $_.CommandLine -and "
        "($_.CommandLine -like '*stc_progress_monitor.py*') -and "
        f"($_.CommandLine -like '*{escaped_workdir}*' -or $_.CommandLine -like '*{escaped_lock}*') "
        "} | Select-Object -ExpandProperty ProcessId"
    )
    try:
        completed = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", command],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            timeout=8,
            check=False,
        )
    except Exception:
        return
    pids: list[int] = []
    for raw in (completed.stdout or "").splitlines():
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
        except Exception:
            pass


class ProgressMonitorApp:
    def __init__(self, args: argparse.Namespace) -> None:
        self.args = args
        self.lock_path = Path(args.lock)
        self.running_cache = {"value": False, "checked_at": 0.0}
        self.compact = bool(args.mini)
        self.closed = False
        self.done_detected_at = 0.0
        self.stop_detected_at = 0.0
        self.stale_detected_at = 0.0
        self.done_close_delay_s = 3.0
        self.stop_close_delay_s = 6.0
        self.stale_limit_s = 300.0
        self.stale_close_delay_s = 10.0
        self.stop_request_pending = False

        self.root = tk.Tk()
        try:
            self.root.withdraw()
        except Exception:
            pass
        self.root.title("STC Progress Monitor (Separate Window)")
        self.root.geometry(("460x92" if self.compact else "560x420") + "+0+0")
        self.root.resizable(False, False)
        try:
            self.root.attributes("-alpha", 0.98)
            self.root.attributes("-topmost", False)
        except Exception:
            pass
        self.root.configure(bg="white")
        self.root.option_add("*Font", ("Tahoma", 9))
        self.root.protocol("WM_DELETE_WINDOW", self._close)

        self._build_ui()
        self._place_window()
        try:
            self.root.update_idletasks()
            set_passive_window_style(self.root)
            self.root.deiconify()
        except Exception:
            pass
        self._apply_no_activate()
        self.root.after(1200, self._apply_no_activate)
        self.root.after(100, self.refresh)

    def _build_ui(self) -> None:
        outer = tk.Frame(self.root, bg="white", padx=10, pady=8)
        outer.pack(fill="both", expand=True)

        header = tk.Frame(outer, bg="white")
        header.pack(fill="x", pady=(0, 6))

        self.badge = tk.Label(header, text="RUN", bg="#1565C0", fg="white", padx=8, pady=2, font=("Tahoma", 9, "bold"))
        self.badge.pack(side="left")
        self.status_var = tk.StringVar(value="Preparing")
        tk.Label(header, textvariable=self.status_var, bg="white", fg="#111827", anchor="w", font=("Tahoma", 9, "bold")).pack(
            side="left", padx=(8, 0)
        )
        self.updated_var = tk.StringVar(value="")
        header_tools = tk.Frame(header, bg="white")
        header_tools.pack(side="right")
        self.updated_label = tk.Label(header_tools, textvariable=self.updated_var, bg="white", fg="#6B7280", anchor="e")
        self.updated_label.pack(side="right")
        self.minimize_button = self._create_header_button(header_tools, "Min", self._minimize_window)
        self.minimize_button.pack(side="right", padx=(6, 0))
        self.stop_button = self._create_header_button(
            header_tools,
            "Stop",
            self._request_soft_stop,
            bg="#FEE2E2",
            fg="#991B1B",
            activebackground="#FECACA",
            activeforeground="#7F1D1D",
        )
        self.stop_button.pack(side="right", padx=(0, 6))
        self.compact_button = self._create_header_button(
            header_tools,
            "Expand" if self.compact else "Compact",
            self._toggle_compact,
        )
        self.compact_button.pack(side="right", padx=(0, 6))

        self.mini_var = tk.StringVar(value="Separate status window - not Chromium.")
        self.mini_label = tk.Label(
            outer,
            textvariable=self.mini_var,
            bg="white",
            fg="#111827",
            anchor="w",
            justify="left",
            wraplength=430,
            font=("Tahoma", 9, "bold"),
        )
        self.mini_label.pack(fill="x")

        self.body = tk.Frame(outer, bg="white")
        if not self.compact:
            self.body.pack(fill="both", expand=True)

        grid = tk.Frame(self.body, bg="white")
        grid.pack(fill="x")

        self.value_vars = {}
        rows = [
            (bilingual_label("Giai doan", "Phase"), "phase"),
            (bilingual_label("Dang lam", "Action"), "action"),
            (bilingual_label("Tong portal", "Portal batch"), "portal"),
            (bilingual_label("Quet lieu", "Scrape"), "scrape"),
            (bilingual_label("Tai file", "Download"), "download"),
            (bilingual_label("Ket qua moi", "Latest result"), "result"),
            (bilingual_label("File/output", "Latest output"), "output"),
            (bilingual_label("Loi moi", "Latest issue"), "issue"),
            (bilingual_label("Ho so hien tai", "Current record"), "record"),
            (bilingual_label("So ky hieu", "Current symbol"), "symbol"),
            (bilingual_label("Do tre web", "Web latency"), "latency"),
            (bilingual_label("Tong ket", "Status tally"), "health"),
            (bilingual_label("Thu lai", "Retry"), "retry"),
        ]
        for idx, (label, key) in enumerate(rows):
            tk.Label(grid, text=label, bg="white", fg="#374151", anchor="w", width=18, justify="left").grid(row=idx, column=0, sticky="nw", pady=1)
            self.value_vars[key] = tk.StringVar(value="-")
            tk.Label(grid, textvariable=self.value_vars[key], bg="white", fg="#111827", anchor="w", justify="left").grid(
                row=idx, column=1, sticky="w", pady=1
            )

        bars = tk.Frame(self.body, bg="white")
        bars.pack(fill="x", pady=(8, 4))
        self.scrape_bar = ttk.Progressbar(bars, orient="horizontal", length=390, mode="determinate", maximum=100)
        self.scrape_bar.pack(fill="x", pady=(0, 4))
        self.download_bar = ttk.Progressbar(bars, orient="horizontal", length=390, mode="determinate", maximum=100)
        self.download_bar.pack(fill="x")

        self.summary_var = tk.StringVar(value="")
        self.summary_label = tk.Label(
            self.body,
            textvariable=self.summary_var,
            bg="white",
            fg="#111827",
            justify="left",
            anchor="w",
            wraplength=510,
            font=("Tahoma", 9, "bold"),
        )
        self.summary_label.pack(fill="x", pady=(8, 0))

        self.detail_var = tk.StringVar(value="")
        self.detail_label = tk.Label(
            self.body,
            textvariable=self.detail_var,
            bg="white",
            fg="#1F2937",
            justify="left",
            anchor="w",
            wraplength=510,
        )
        self.detail_label.pack(fill="x", pady=(8, 0))

        header.bind("<Double-Button-1>", lambda _event: self._toggle_compact())
        self.badge.bind("<Double-Button-1>", lambda _event: self._toggle_compact())

    def _create_header_button(
        self,
        parent: tk.Widget,
        text: str,
        command,
        *,
        bg: str = "#F3F4F6",
        fg: str = "#111827",
        activebackground: str = "#E5E7EB",
        activeforeground: str = "#111827",
    ) -> tk.Button:
        return tk.Button(
            parent,
            text=text,
            command=command,
            bg=bg,
            fg=fg,
            activebackground=activebackground,
            activeforeground=activeforeground,
            bd=0,
            relief="flat",
            padx=8,
            pady=1,
            cursor="hand2",
            font=("Tahoma", 8, "bold"),
            takefocus=0,
        )

    def _place_window(self) -> None:
        try:
            self.root.update_idletasks()
            width = self.root.winfo_width() or 430
            height = self.root.winfo_height() or 260
            screen_w = self.root.winfo_screenwidth()
            screen_h = self.root.winfo_screenheight()
            pos_x = max(12, screen_w - width - 18)
            pos_y = max(12, screen_h - height - 88)
            self.root.geometry(f"{width}x{height}+{pos_x}+{pos_y}")
        except Exception:
            pass
        try:
            set_passive_window_style(self.root)
        except Exception:
            pass

    def _resize_window(self, height: int) -> None:
        try:
            self.root.update_idletasks()
            width = self.root.winfo_width() or 430
            pos_x = max(12, self.root.winfo_x())
            pos_y = max(12, self.root.winfo_y())
            self.root.geometry(f"{width}x{height}+{pos_x}+{pos_y}")
        except Exception:
            pass

    def _apply_no_activate(self) -> None:
        if os.name != "nt":
            return
        try:
            import ctypes

            SWP_NOSIZE = 0x0001
            SWP_NOMOVE = 0x0002
            SWP_NOZORDER = 0x0004
            SWP_NOACTIVATE = 0x0010
            SWP_SHOWWINDOW = 0x0040
            ctypes.windll.user32.SetWindowPos(
                int(self.root.winfo_id()),
                0,
                0,
                0,
                0,
                0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_SHOWWINDOW,
            )
        except Exception:
            pass

    def _toggle_compact(self) -> None:
        self.compact = not self.compact
        if self.compact:
            self.body.pack_forget()
            self.compact_button.configure(text="Expand")
            self._resize_window(92)
        else:
            self.body.pack(fill="both", expand=True)
            self.compact_button.configure(text="Compact")
            self._resize_window(468)
        self.root.after(80, self._apply_no_activate)

    def _minimize_window(self) -> None:
        try:
            self.root.iconify()
        except Exception:
            pass

    def _request_soft_stop(self) -> None:
        if self.stop_request_pending:
            return
        request_path = str(getattr(self.args, "stop_request", "") or "").strip()
        if not request_path:
            self.summary_var.set("Stop request path missing.")
            self.detail_var.set(
                "Khong co duong dan stop request. Hay restart bang ban moi de dung mem. | Missing stop-request path."
            )
            return
        payload = {
            "requested_at": datetime.now().isoformat(timespec="seconds"),
            "requested_by": "mini_monitor",
            "action": "soft_stop_and_save_checkpoint",
        }
        try:
            request_file = Path(request_path)
            request_file.parent.mkdir(parents=True, exist_ok=True)
            request_file.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
            self.stop_request_pending = True
            self.stop_button.configure(text="Stopping", state="disabled")
            self.summary_var.set("Dang dung mem va luu checkpoint... | Stopping safely...")
            self.detail_var.set(
                "Bot se luu checkpoint roi thoat sach de lan sau resume tiep. | The bot will save a checkpoint then exit cleanly."
            )
        except Exception as exc:
            self.summary_var.set("Khong gui duoc lenh dung mem. | Soft stop request failed.")
            self.detail_var.set(short_text(str(exc), 160))

    def _task_running(self) -> bool:
        now = time.time()
        if now - self.running_cache["checked_at"] < 5.0:
            return bool(self.running_cache["value"])
        value = task_running("daily_task_vb_den.py")
        self.running_cache = {"value": value, "checked_at": now}
        return value

    def _set_bar(self, bar: ttk.Progressbar, *, current: int | None, total: int | None, active: bool) -> None:
        try:
            bar.stop()
            if active and (current is None or total in (None, 0)):
                bar.configure(mode="indeterminate", maximum=100, value=0)
                bar.start(12)
            else:
                bar.configure(mode="determinate", maximum=max(int(total or 100), 1), value=int(current or 0))
        except Exception:
            pass

    def _mark_done_close(self, now: float, message: str) -> bool:
        if self.done_detected_at <= 0:
            self.done_detected_at = now
        remaining = max(0, int(round(self.done_close_delay_s - (now - self.done_detected_at))))
        self.summary_var.set(short_text(message, 120))
        self.detail_var.set(
            f"{short_text(message, 150)} Auto close in {remaining}s | Tu dong dong sau {remaining}s."
        )
        if now - self.done_detected_at >= self.done_close_delay_s:
            self._close()
            return True
        return False

    def _mark_stop_close(self, now: float, message: str) -> bool:
        if self.stop_detected_at <= 0:
            self.stop_detected_at = now
        remaining = max(0, int(round(self.stop_close_delay_s - (now - self.stop_detected_at))))
        self.summary_var.set(short_text(message, 120))
        self.detail_var.set(
            f"{short_text(message, 150)} Auto close in {remaining}s | Tu dong dong sau {remaining}s."
        )
        if now - self.stop_detected_at >= self.stop_close_delay_s:
            self._close()
            return True
        return False

    def _mark_stale_close(self, now: float, message: str) -> bool:
        if self.stale_detected_at <= 0:
            self.stale_detected_at = now
        remaining = max(0, int(round(self.stale_close_delay_s - (now - self.stale_detected_at))))
        self.summary_var.set(short_text(message, 120))
        self.detail_var.set(
            f"{short_text(message, 150)} Auto close in {remaining}s | Tu dong dong sau {remaining}s."
        )
        if now - self.stale_detected_at >= self.stale_close_delay_s:
            self._close()
            return True
        return False

    def _reset_close_watchers(self) -> None:
        self.done_detected_at = 0.0
        self.stop_detected_at = 0.0
        self.stale_detected_at = 0.0

    def refresh(self) -> None:
        if self.closed:
            return
        checkpoint = read_json_file(Path(self.args.checkpoint))
        snapshot = read_json_file(Path(self.args.snapshot))
        log_state = parse_log_state(Path(self.args.log))
        metrics = parse_progress_metrics(snapshot.get("detail"), snapshot.get("summary"), log_state.get("detail"))
        detail_download_current, detail_download_total = parse_download_progress(
            snapshot.get("detail"),
            snapshot.get("summary"),
            log_state.get("detail"),
        )
        running = self._task_running()
        now = time.time()
        snapshot_updated_at = float(snapshot.get("updated_at", 0.0) or 0.0)
        snapshot_age_s = (now - snapshot_updated_at) if snapshot_updated_at > 0 else float("inf")

        stage_raw = snapshot.get("stage") or checkpoint.get("last_stage") or log_state.get("phase") or "Idle"
        stage = pretty_stage(stage_raw)
        scrape_rows = int(checkpoint.get("scraped_rows", 0) or 0)
        scrape_page = int(checkpoint.get("last_scraped_page", 0) or 0)
        if isinstance(log_state.get("scrape_page"), int):
            scrape_page = max(scrape_page, int(log_state["scrape_page"]))
        snapshot_page_current = snapshot.get("page_current")
        if isinstance(snapshot_page_current, int):
            scrape_page = max(scrape_page, int(snapshot_page_current))
        elif isinstance(metrics.get("page_current"), int):
            scrape_page = max(scrape_page, int(metrics["page_current"]))
        download_current = snapshot.get("current") if "Download" in str(snapshot.get("stage", "")) else None
        download_total = snapshot.get("total") if "Download" in str(snapshot.get("stage", "")) else None
        if isinstance(detail_download_current, int) and isinstance(detail_download_total, int):
            if not isinstance(download_total, int) or detail_download_total > 0:
                download_total = detail_download_total
            if not isinstance(download_current, int) or detail_download_current > int(download_current or 0):
                download_current = detail_download_current
        if download_current is None:
            download_current = checkpoint.get("download_cursor") or log_state.get("download_current")
        if download_total is None:
            download_total = checkpoint.get("download_total") or log_state.get("download_total")
        ok_count = int(snapshot.get("ok_count") or len(checkpoint.get("processed_ids", []) or []) or 0)
        retry_label = log_state.get("retry_label") or "-"
        scrape_ping_text = snapshot.get("ping_text") or metrics.get("ping_text")
        download_wait_text = snapshot.get("download_wait_text") or ""
        download_signal = str(snapshot.get("download_signal") or "").strip()
        latency_parts: list[str] = []
        if scrape_ping_text:
            latency_parts.append(f"scrape {scrape_ping_text}")
        if download_wait_text:
            signal_suffix = ""
            if download_signal and download_signal not in {"download_event", "network_response"}:
                signal_suffix = f" {download_signal}"
            elif download_signal == "network_response":
                signal_suffix = " net"
            elif download_signal == "download_event":
                signal_suffix = " evt"
            latency_parts.append(f"dl {download_wait_text}{signal_suffix}")
        latency = " | ".join(latency_parts) if latency_parts else (log_state.get("latency") or "-")
        record_id = snapshot.get("record_id") or checkpoint.get("current_record_id", "") or checkpoint.get("last_success_record_id", "")
        tridrecord = checkpoint.get("current_tridrecord", "")
        symbol = snapshot.get("symbol") or checkpoint.get("current_symbol", "") or checkpoint.get("last_success_symbol", "")
        last_result = snapshot.get("last_result") or log_state.get("last_result") or ""
        last_output = snapshot.get("last_output") or log_state.get("last_output") or ""
        last_issue = snapshot.get("last_issue") or log_state.get("last_issue") or ""
        summary = short_text(snapshot.get("summary") or "", 120)
        detail = (
            snapshot.get("detail")
            or checkpoint.get("last_error")
            or log_state.get("detail")
            or ""
        )
        detail = short_text(detail, 170)
        updated_at = snapshot.get("updated_iso") or checkpoint.get("last_updated") or log_state.get("last_timestamp") or ""
        portal_total_text = str(snapshot.get("portal_total_text") or metrics.get("portal_total_text") or checkpoint.get("total_tasks") or "?").strip() or "?"
        portal_current = snapshot.get("portal_current")
        if not isinstance(portal_current, int):
            portal_current = metrics.get("portal_current")
        portal_seen_count = snapshot.get("portal_seen_count")
        if not isinstance(portal_seen_count, int):
            portal_seen_count = portal_current
        portal_current_text = str(portal_current) if portal_current is not None else (str(scrape_rows) if scrape_rows else "?")
        page_total_text = str(
            snapshot.get("page_total_text")
            or metrics.get("page_total_text")
            or checkpoint.get("portal_total_pages")
            or "?"
        ).strip() or "?"
        if stage == "Download" and page_total_text in {"", "1", "?"} and scrape_page > 1:
            checkpoint_page_total = int(checkpoint.get("portal_total_pages", 0) or 0)
            page_total_text = str(checkpoint_page_total if checkpoint_page_total > 1 else scrape_page)
        keep_count = snapshot.get("keep_count") if isinstance(snapshot.get("keep_count"), int) else metrics.get("keep_count")
        skip_count = snapshot.get("skip_count") if isinstance(snapshot.get("skip_count"), int) else metrics.get("skip_count")
        eta_text = str(snapshot.get("eta_text") or metrics.get("eta_text") or "--:--").strip() or "--:--"
        found_rows = log_state.get("page_found_rows")
        error_count = int(snapshot.get("error_count") or 0)
        download_handled = snapshot.get("download_handled_count")
        if isinstance(detail_download_current, int):
            if not isinstance(download_handled, int) or detail_download_current > int(download_handled or 0):
                download_handled = detail_download_current
        quarantine_count = int(log_state.get("quarantine_count", 0) or 0)
        signal_text = derive_headless_signal(
            stage=stage,
            summary=summary,
            detail=detail,
            symbol=str(symbol or ""),
            retry_label=retry_label,
            last_issue=str(last_issue or ""),
        )

        status_label = "Running" if running else "Stopped"
        badge_bg = "#1565C0"
        badge_text = "RUN"
        if "Fatal" in str(stage_raw) or "Alert" in stage:
            badge_bg = "#C62828"
            badge_text = "ERR"
        elif "StopRequested" in str(stage_raw):
            badge_bg = "#B45309"
            badge_text = "STOP"
        elif retry_label != "-" or "warning" in str(log_state.get("detail", "")).lower():
            badge_bg = "#D68910"
            badge_text = "WAIT"
        elif not running:
            badge_bg = "#6B7280"
            badge_text = "STOP"
        elif stage == "Done":
            badge_bg = "#17803D"
            badge_text = "DONE"

        self.badge.configure(text=badge_text, bg=badge_bg)
        self.status_var.set(status_label)
        self.updated_var.set(short_text(updated_at, 19))
        self.value_vars["phase"].set(stage)
        action_text = summary or detail or "-"
        if stage == "Download" and retry_label != "-":
            action_text = f"Retry current file | Thu lai file hien tai ({retry_label})"
        elif stage == "Download" and summary:
            action_text = summary
        elif stage == "Scrape" and summary:
            action_text = summary
        self.value_vars["action"].set(short_text(action_text, 72))
        self.value_vars["portal"].set(
            f"batch {portal_total_text} | seen {portal_current_text} | page {scrape_page}/{page_total_text} | eta {eta_text}"
        )
        scrape_suffix = f" | +{int(found_rows)} rows" if isinstance(found_rows, int) else ""
        scrape_core = f"{scrape_rows} rows | keep {int(keep_count)} | skip {int(skip_count)}" if keep_count is not None and skip_count is not None else f"{scrape_rows} rows | page {scrape_page}"
        self.value_vars["scrape"].set(
            f"{scrape_core}{scrape_suffix}" if scrape_rows or scrape_page or keep_count is not None else "-"
        )
        if not isinstance(download_handled, int):
            if download_total:
                download_handled = int(download_current or 0)
            else:
                download_handled = int((ok_count or 0) + (skip_count or 0) + error_count)
        if download_total:
            self.value_vars["download"].set(
                f"handled {int(download_handled or 0)}/{int(download_total)} | ok {ok_count} | skip {int(skip_count or 0)} | err {error_count}"
            )
        else:
            self.value_vars["download"].set(
                f"handled {int(download_handled or 0)} | ok {ok_count} | skip {int(skip_count or 0)} | err {error_count}"
            )
        self.value_vars["result"].set(short_text(last_result or "-", 40))
        self.value_vars["output"].set(short_text(last_output or "-", 52))
        self.value_vars["issue"].set(short_text(last_issue or "-", 72))
        record_text = record_id or "-"
        if tridrecord:
            record_text = f"{record_text} | trid {tridrecord}"
        self.value_vars["record"].set(short_text(record_text, 40))
        self.value_vars["symbol"].set(short_text(symbol or "-", 34))
        latency_with_signal = f"{signal_text} | {latency}" if latency and latency != "-" else signal_text
        self.value_vars["latency"].set(latency_with_signal)
        self.value_vars["health"].set(
            f"ok {ok_count} | err {error_count} | skip {int(skip_count or 0)} | quar {quarantine_count}"
        )
        self.value_vars["retry"].set(retry_label)
        if stage == "Scrape":
            mini_progress = (
                f"Scrape {portal_current_text}/{portal_total_text} | page {scrape_page}/{page_total_text}"
            )
            mini_latency = latency if latency and latency != "-" else f"eta {eta_text}"
            self.mini_var.set(
                short_text(
                    (
                        f"Monitor | {signal_text} | {mini_progress} | keep {int(keep_count or 0)} | skip {int(skip_count or 0)}"
                        f" | Excel updates at export"
                    ),
                    110,
                )
            )
            detail = (
                detail
                or "Dang scrape live tren portal. File Excel chi duoc cap nhat khi vao pha export/cuoi batch. | "
                "Live scrape is running. Excel updates only during export/finalization."
            )
        else:
            mini_progress = (
                f"Download {int(download_handled or download_current or 0)}/{int(download_total)}"
                if download_total
                else f"{stage} | handled {int(download_handled or 0)}"
            )
            mini_latency = latency if latency and latency != "-" else f"eta {eta_text}"
            self.mini_var.set(
                short_text(
                    f"Monitor | {signal_text} | {mini_progress} | OK {ok_count} | Skip {int(skip_count or 0)} | Err {error_count} | {mini_latency}",
                    110,
                )
            )
        self.summary_var.set(summary or short_text(stage_raw, 120))
        self.detail_var.set(
            detail
            or "Running. Watch Result/Output/Issue to know the real outcome. | Dang chay. Xem Ket qua/File/Loi de biet ket qua that."
        )

        scrape_current = snapshot.get("current") if "Scrape" in str(snapshot.get("stage", "")) else None
        scrape_total = snapshot.get("total") if "Scrape" in str(snapshot.get("stage", "")) else None
        if scrape_current is None and portal_current is not None:
            scrape_current = portal_current
        if scrape_total is None:
            scrape_total = parse_metric_int(portal_total_text)
        self._set_bar(self.scrape_bar, current=scrape_current, total=scrape_total, active=stage == "Scrape")
        self._set_bar(
            self.download_bar,
            current=int(download_current or 0) if download_total else None,
            total=int(download_total or 0) if download_total else None,
            active=stage == "Download",
        )
        terminal_stage = str(stage_raw or "").strip().lower()
        terminal_message = summary or detail or "Task completed."
        if terminal_stage in {"done", "browserclosed", "fatalerror", "fatal_stop", "error", "stoprequested"} or stage in {
            "Done",
            "Browser closed",
            "Stop requested",
        }:
            if self._mark_done_close(now, terminal_message):
                return
        elif not running:
            if self._mark_stop_close(now, "Task is no longer running."):
                return
        elif snapshot_updated_at > 0 and snapshot_age_s >= self.stale_limit_s:
            stale_message = (
                f"No progress update for {int(snapshot_age_s)}s. Closing stale monitor."
            )
            if self._mark_stale_close(now, stale_message):
                return
        else:
            self._reset_close_watchers()

        if not self.closed:
            self.root.after(1000, self.refresh)

    def _close(self) -> None:
        self.closed = True
        try:
            self.root.destroy()
        except Exception:
            pass


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser()
    parser.add_argument("--workdir", required=True)
    parser.add_argument("--log", required=True)
    parser.add_argument("--checkpoint", required=True)
    parser.add_argument("--snapshot", required=True)
    parser.add_argument("--task-log", required=False, default="")
    parser.add_argument("--lock", required=True)
    parser.add_argument("--stop-request", required=False, default="")
    parser.add_argument("--mini", action="store_true", help="Start in compact mini mode.")
    parser.add_argument("--full", action="store_true", help="Start expanded.")
    args = parser.parse_args()
    env_mini = str(os.environ.get("STC_PROGRESS_MINI", "1") or "").strip().lower()
    if args.full:
        args.mini = False
    elif args.mini or env_mini in {"1", "true", "yes", "on"}:
        args.mini = True
    return args


def main() -> int:
    args = parse_args()
    kill_sibling_monitors(workdir=args.workdir, lock_arg=args.lock, keep_pid=os.getpid())
    lock_path = Path(args.lock)
    if not claim_lock(lock_path):
        return 0
    atexit.register(release_lock, lock_path)
    app = ProgressMonitorApp(args)
    app.root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
