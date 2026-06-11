# -*- coding: utf-8 -*-
"""Cross-platform setup/packaging launcher for STC VB Den.

This is the single source of truth for Windows, macOS, and Linux setup.
Shell wrappers (`TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat`, `setup.sh`) only find a Python interpreter and
delegate here.
"""

from __future__ import annotations

import argparse
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import time
import urllib.request
import zipfile
from pathlib import Path


ROOT = Path(__file__).absolute().parent
LOCAL_RUNTIME_ROOT = Path(
    os.environ.get(
        "STC_LOCAL_RUNTIME_ROOT",
        str(Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "STC_AI_RUNTIME" / "task_daily_vb_di"),
    )
).expanduser()
VENV_DIR = LOCAL_RUNTIME_ROOT / ".venv"
REQ_FILE = ROOT / "requirements.txt"
REQ_FILES = {
    "core": ROOT / "requirements.txt",
    "pdf": ROOT / "requirements-pdf.txt",
    "ocr": ROOT / "requirements-ocr.txt",
    "advanced": ROOT / "requirements-ocr-advanced.txt",
}
PROFILE_IMPORT_SPECS = {
    "core": ["pandas", "openpyxl", "playwright"],
    "pdf": ["pandas", "openpyxl", "playwright", "pypdf", "docx", "cryptography", "fitz", "pdfplumber", "pymupdf4llm", "markitdown"],
    "ocr": ["pandas", "openpyxl", "playwright", "pypdf", "docx", "cryptography", "fitz", "pdfplumber", "pymupdf4llm", "markitdown", "pytesseract", "ocrmypdf"],
    "advanced": ["pandas", "openpyxl", "playwright", "pypdf", "docx", "cryptography", "fitz", "pdfplumber", "pymupdf4llm", "markitdown", "pytesseract", "ocrmypdf", "paddleocr", "marker"],
}
WHEELHOUSE_DIR = ROOT / "wheelhouse"
PORTABLE_DIR = ROOT / "portable_build"
LOCAL_TEMP = LOCAL_RUNTIME_ROOT / ".tmp"
BROWSERS_DIR = LOCAL_RUNTIME_ROOT / ".ms-playwright"
TASK_SCRIPT = ROOT / "daily_task_vb_di.py"
RESET_SCRIPT = ROOT / "reset_task_test.py"
CONFIG_PATH = ROOT / "config.json"
CONFIG_TEMPLATE = ROOT / "config.template.json"
SECRETS_PATH = ROOT / "config.secrets.json"
SECRETS_TEMPLATE = ROOT / "config.secrets.template.json"
DOC_PATH = ROOT / "docs" / "STC_VB_DEN_PORTABLE_FULL.md"
CODEX_BUNDLED_PYTHON = (
    Path.home()
    / ".cache"
    / "codex-runtimes"
    / "codex-primary-runtime"
    / "dependencies"
    / "python"
    / "python.exe"
)
DEFAULT_AIAGENT_PROJECT_ROOT = Path(
    os.environ.get(
        "STC_AIAGENT_PROJECT_ROOT",
        r"C:\Users\VAIAGENT\OneDrive\Documents\AIAGENT-PROJECT\VPDT Project\task_daily_vb_di",
    )
).expanduser()

PORTABLE_SOURCE_FILES = [  # VB Di task
    "daily_task_vb_di.py",
    "stc_progress_monitor.py",
    "utils.py",
    "behavior_telemetry.py",
    "backup_policy.py",
    "dependency_doctor.py",
    "portable_setup.py",
    "reset_task_test.py",
    "TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat",
    "setup.sh",
    "requirements.txt",
    "requirements-pdf.txt",
    "requirements-ocr.txt",
    "requirements-ocr-advanced.txt",
    "runtime_rules.jsonc",
    "config.json",
    "config.from_running_project.json",
    "config.template.json",
    "config.secrets.template.json",
    "AGENT.md",
    "HANDOFF_LATEST.md",
    "HANDOFF_RESTART_2026-04-30.md",
    "SKILL.md",
    "runtime_rules.txt",
    # OCR / PDF batch scanner (separate phase from portal scrape)
    # OCR system installer (run once on a new PC to set up Tesseract + Ghostscript)
]

SYNC_SOURCE_DIRS = [
    "docs",
    "backup",
    ".browser_state",
    "wheelhouse",
    "logs",
    "processed",
    "stable_point",
]

TRANSIENT_DIR_NAMES = {
    ".tmp",
    ".ruff_cache",
    "__pycache__",
}

EXCLUDED_TOP_LEVEL_FILE_NAMES = {
    "config.from_running_project.json",
}


def _is_windows() -> bool:
    return os.name == "nt"


def _venv_python() -> Path:
    if _is_windows():
        return VENV_DIR / "Scripts" / "python.exe"
    return VENV_DIR / "bin" / "python"


def _runtime_summary() -> str:
    return (
        f"[setup] Local runtime root: {LOCAL_RUNTIME_ROOT}\n"
        f"[setup] Local venv: {VENV_DIR}\n"
        f"[setup] Local Playwright browsers: {BROWSERS_DIR}\n"
        f"[setup] Local temp: {LOCAL_TEMP}"
    )


def _normalize_dep_profile(raw: str | None) -> str:
    value = str(raw or "").strip().lower()
    if value in REQ_FILES:
        return value
    return "core"


def _requirements_file(profile: str) -> Path:
    return REQ_FILES[_normalize_dep_profile(profile)]


def _requirements_args(profile: str) -> list[str]:
    req_file = _requirements_file(profile)
    if req_file.exists():
        return ["-r", str(req_file)]
    if REQ_FILE.exists():
        return ["-r", str(REQ_FILE)]
    return ["pandas", "openpyxl", "playwright"]


def _python_minor_version(py: Path) -> tuple[int, int] | None:
    proc = subprocess.run(
        [
            str(py),
            "-c",
            "import sys; print(f'{sys.version_info[0]}.{sys.version_info[1]}')",
        ],
        cwd=str(ROOT),
        text=True,
        capture_output=True,
        timeout=20,
        check=False,
    )
    if proc.returncode != 0:
        return None
    raw = (proc.stdout or "").strip()
    try:
        major, minor = raw.split(".", 1)
        return int(major), int(minor)
    except Exception:
        return None


def _warn_if_profile_prefers_older_python(py: Path, profile: str) -> None:
    profile = _normalize_dep_profile(profile)
    if profile == "core" or not _is_windows():
        return
    version = _python_minor_version(py)
    if version and version >= (3, 14):
        print(
            "[setup] Note: OCR/PDF profiles are most reliable on Python 3.11 for wheel coverage. "
            "If install fails, rerun with --recreate-venv so setup rebuilds the environment on Python 3.11.",
            flush=True,
        )


def _extra_python_probe_paths() -> list[Path]:
    patterns = (
        "uv\\python\\*\\python.exe",
        "AppData\\Roaming\\uv\\python\\*\\python.exe",
    )
    out: list[Path] = []
    for raw in (
        os.environ.get("APPDATA", ""),
        os.environ.get("LOCALAPPDATA", ""),
        os.environ.get("USERPROFILE", ""),
        str(Path.home()),
    ):
        if not raw:
            continue
        root = Path(raw)
        for pattern in patterns:
            out.extend(path for path in root.glob(pattern) if path.exists())
    unique: list[Path] = []
    seen: set[str] = set()
    for path in out:
        key = str(path).lower()
        if key not in seen:
            unique.append(path)
            seen.add(key)
    return unique


def _running_inside_target_venv(py: Path) -> bool:
    try:
        return py.resolve() == Path(sys.executable).resolve()
    except Exception:
        return False


def _run(
    cmd: list[str | os.PathLike[str]],
    *,
    timeout: int | None = None,
    check: bool = False,
    env: dict[str, str] | None = None,
) -> subprocess.CompletedProcess[str]:
    printable = " ".join(str(part) for part in cmd)
    print(f"[setup] {printable}", flush=True)
    merged_env = os.environ.copy()
    merged_env["PYTHONUTF8"] = "1"
    merged_env["PYTHONIOENCODING"] = "utf-8"
    merged_env["PIP_DISABLE_PIP_VERSION_CHECK"] = "1"
    merged_env["PIP_NO_PYTHON_VERSION_WARNING"] = "1"
    merged_env["PYTHONNOUSERSITE"] = "1"
    LOCAL_TEMP.mkdir(exist_ok=True)
    merged_env["TMP"] = str(LOCAL_TEMP)
    merged_env["TEMP"] = str(LOCAL_TEMP)
    merged_env["TMPDIR"] = str(LOCAL_TEMP)
    BROWSERS_DIR.mkdir(exist_ok=True)
    merged_env["PLAYWRIGHT_BROWSERS_PATH"] = str(BROWSERS_DIR)
    if env:
        merged_env.update(env)
    proc = subprocess.run(
        [str(part) for part in cmd],
        cwd=str(ROOT),
        text=True,
        timeout=timeout,
        env=merged_env,
        check=False,
    )
    if check and proc.returncode != 0:
        raise RuntimeError(f"Command failed ({proc.returncode}): {printable}")
    return proc


def _candidate_python_commands() -> list[list[str]]:
    out: list[list[str]] = []
    env_py = os.environ.get("STC_PYTHON")
    if env_py:
        out.append([env_py])
    if _is_windows() and CODEX_BUNDLED_PYTHON.exists():
        out.append([str(CODEX_BUNDLED_PYTHON)])
    for path in _extra_python_probe_paths():
        out.append([str(path)])
    if shutil.which("py"):
        # Prefer standard CPython with the widest current binary-wheel coverage first.
        out.extend([["py", "-3.11"], ["py", "-3.12"], ["py", "-3.13"], ["py", "-3.14"], ["py", "-3"], ["py", "-3.14t"]])
    for name in ("python3", "python"):
        if shutil.which(name):
            out.append([name])
    out.append([sys.executable])
    unique: list[list[str]] = []
    seen: set[str] = set()
    for cmd in out:
        key = "\0".join(cmd)
        if key not in seen:
            unique.append(cmd)
            seen.add(key)
    return unique


def _verify_runtime(py: Path, profile: str = "core") -> bool:
    modules = PROFILE_IMPORT_SPECS[_normalize_dep_profile(profile)]
    proc = subprocess.run(
        [
            str(py),
            "-c",
            (
                "import importlib, importlib.util; "
                f"required={modules!r}; "
                "failed=[]\n"
                "for name in required:\n"
                "    try:\n"
                "        importlib.import_module(name)\n"
                "    except Exception as exc:\n"
                "        failed.append(f'{name}:{type(exc).__name__}')\n"
                "assert not failed, failed; "
                "assert importlib.util.find_spec('pip.__main__') is not None; "
                "assert importlib.util.find_spec('playwright.__main__') is not None; "
                "print('runtime-ok')"
            ),
        ],
        cwd=str(ROOT),
        text=True,
        capture_output=True,
        timeout=45,
        check=False,
    )
    return proc.returncode == 0


def _ensure_pip(py: Path) -> None:
    def _pip_ready() -> bool:
        probe = subprocess.run(
            [str(py), "-c", "import importlib.util; print(importlib.util.find_spec('pip.__main__') is not None)"],
            cwd=str(ROOT),
            text=True,
            capture_output=True,
            timeout=20,
            check=False,
        )
        return probe.returncode == 0 and probe.stdout.strip().lower() == "true"

    if _pip_ready():
        return

    _run([str(py), "-m", "ensurepip", "--upgrade", "--default-pip"], timeout=300, check=True)
    if _pip_ready():
        _run([str(py), "-m", "pip", "install", "--upgrade", "pip"], timeout=900, check=True)
        return

    site_packages = py.parent.parent / "Lib" / "site-packages"
    for broken_path in [
        site_packages / "pip",
        *site_packages.glob("pip-*.dist-info"),
        *site_packages.glob("pip-*.egg-info"),
    ]:
        _remove_path(broken_path)

    LOCAL_TEMP.mkdir(exist_ok=True)
    bootstrap = LOCAL_TEMP / "get-pip.py"
    urllib.request.urlretrieve("https://bootstrap.pypa.io/get-pip.py", bootstrap)
    _run([str(py), str(bootstrap), "--ignore-installed", "pip"], timeout=1200, check=True)
    if not _pip_ready():
        raise RuntimeError("pip bootstrap failed even after get-pip.py fallback.")


def _python_is_free_threaded(py: Path) -> bool:
    proc = subprocess.run(
        [
            str(py),
            "-c",
            "import sys; print('free-threading build' in sys.version.lower())",
        ],
        cwd=str(ROOT),
        text=True,
        capture_output=True,
        timeout=20,
        check=False,
    )
    return proc.returncode == 0 and proc.stdout.strip().lower() == "true"


def _best_non_free_threaded_python() -> list[str] | None:
    candidates: list[list[str]] = []
    if _is_windows() and CODEX_BUNDLED_PYTHON.exists():
        candidates.append([str(CODEX_BUNDLED_PYTHON)])
    candidates.extend([[str(path)] for path in _extra_python_probe_paths()])
    if shutil.which("py"):
        candidates.extend([["py", "-3.11"], ["py", "-3.12"], ["py", "-3.13"], ["py", "-3.14"]])
    for raw in (
        os.environ.get("LOCALAPPDATA", ""),
        os.environ.get("USERPROFILE", ""),
        str(Path.home()),
    ):
        if not raw:
            continue
        root = Path(raw)
        for name in ("python.exe",):
            probe = root / name
            if probe.exists():
                candidates.append([str(probe)])
    seen: set[str] = set()
    for cmd in candidates:
        key = "\0".join(cmd)
        if key in seen:
            continue
        seen.add(key)
        try:
            proc = subprocess.run(
                cmd + ["-c", "import sys; print(sys.version)"],
                cwd=str(ROOT),
                text=True,
                capture_output=True,
                timeout=20,
                check=False,
            )
        except Exception:
            continue
        if proc.returncode != 0:
            continue
        version_text = (proc.stdout or "").strip().lower()
        if "free-threading build" in version_text:
            continue
        if not re.search(r"\b3\.(11|12|13|14)\b", version_text):
            continue
        return cmd
    return None


def ensure_venv(*, recreate_if_broken: bool = False, force_recreate: bool = False) -> Path:
    py = _venv_python()
    if py.exists():
        should_recreate = bool(force_recreate)
        if recreate_if_broken and not should_recreate and not _verify_runtime(py):
            should_recreate = True
        elif not should_recreate and _is_windows() and _python_is_free_threaded(py):
            preferred = _best_non_free_threaded_python()
            if preferred:
                print(
                    "[setup] Existing .venv uses free-threaded Python; recreating with standard CPython for better stability.",
                    flush=True,
                )
                should_recreate = True
        if not should_recreate:
            return py
        if _running_inside_target_venv(py):
            raise RuntimeError(
                "Cannot recreate .venv while portable_setup.py is running from that same .venv. "
                "Rerun via TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat/setup.sh or a system Python with --recreate-venv."
            )

    if py.exists():
        print("[setup] Recreating .venv.", flush=True)
        shutil.rmtree(VENV_DIR, ignore_errors=True)

    if not py.exists():
        errors: list[str] = []
        preferred_cmd = _best_non_free_threaded_python() if _is_windows() else None
        candidate_cmds = _candidate_python_commands()
        if preferred_cmd:
            merged = [preferred_cmd]
            merged.extend(cmd for cmd in candidate_cmds if cmd != preferred_cmd)
            candidate_cmds = merged
        for base_cmd in candidate_cmds:
            probe = subprocess.run(
                base_cmd + ["-c", "import sys; print(sys.executable)"],
                cwd=str(ROOT),
                text=True,
                capture_output=True,
                timeout=20,
                check=False,
            )
            if probe.returncode != 0:
                continue
            version_probe = subprocess.run(
                base_cmd + ["-c", "import sys; print(sys.version)"],
                cwd=str(ROOT),
                text=True,
                capture_output=True,
                timeout=20,
                check=False,
            )
            if (
                _is_windows()
                and version_probe.returncode == 0
                and "free-threading build" in (version_probe.stdout or "").lower()
                and preferred_cmd is not None
                and base_cmd != preferred_cmd
            ):
                errors.append(f"{' '.join(base_cmd)}: skipped free-threaded runtime")
                continue

            shutil.rmtree(VENV_DIR, ignore_errors=True)
            proc = _run(base_cmd + ["-m", "venv", str(VENV_DIR)], timeout=180)
            if proc.returncode == 0 and py.exists():
                return py
            errors.append(f"{' '.join(base_cmd)}: normal venv failed")

            shutil.rmtree(VENV_DIR, ignore_errors=True)
            fallback_proc = _run(
                base_cmd + ["-m", "venv", "--system-site-packages", "--without-pip", str(VENV_DIR)],
                timeout=180,
            )
            if fallback_proc.returncode == 0 and py.exists() and _verify_runtime(py):
                print(
                    "[setup] Using .venv with system-site-packages because ensurepip is blocked on this PC.",
                    flush=True,
                )
                return py
            errors.append(f"{' '.join(base_cmd)}: system-site fallback failed")

        raise RuntimeError("Could not create a usable .venv. " + " | ".join(errors[-6:]))

    return _venv_python()


def install_dependencies(py: Path, profile: str = "core") -> None:
    profile = _normalize_dep_profile(profile)
    if _verify_runtime(py, profile):
        print("[setup] Python packages already OK in .venv.", flush=True)
        return

    _ensure_pip(py)
    wheelhouse_has_wheels = WHEELHOUSE_DIR.exists() and any(WHEELHOUSE_DIR.glob("*.whl"))

    # OCR/PDF profiles include packages that may only ship source dists on some platforms.
    # Drop --only-binary for those profiles so pip can build from source when needed.
    ocr_profiles = {"pdf", "ocr", "advanced"}
    binary_flag = [] if profile in ocr_profiles else ["--only-binary=:all:"]

    base_cmd = [
        str(py),
        "-m",
        "pip",
        "install",
        "--upgrade",
        "--ignore-installed",
        *binary_flag,
        "--no-warn-script-location",
    ]

    req_args = _requirements_args(profile)
    if wheelhouse_has_wheels:
        offline_cmd = base_cmd + ["--no-index", "--find-links", str(WHEELHOUSE_DIR)] + req_args
        if _run(offline_cmd, timeout=900).returncode == 0 and _verify_runtime(py, profile):
            print("[setup] Installed dependencies from wheelhouse.", flush=True)
            return
        print("[setup] Wheelhouse is incomplete for this OS/Python; falling back online.", flush=True)

    online_cmd = base_cmd + req_args
    _run(online_cmd, timeout=1200, check=True)
    if not _verify_runtime(py, profile):
        raise RuntimeError("Dependency install completed but runtime verification still failed.")


def install_playwright_browser(py: Path) -> None:
    playwright_exe = py.parent / "playwright.exe"
    if not playwright_exe.exists():
        main_spec = subprocess.run(
            [
                str(py),
                "-c",
                "import importlib.util; print(importlib.util.find_spec('playwright.__main__') is not None)",
            ],
            cwd=str(ROOT),
            text=True,
            capture_output=True,
            timeout=20,
            check=False,
        )
        if main_spec.returncode == 0 and main_spec.stdout.strip().lower() != "true":
            _ensure_pip(py)
            _run([str(py), "-m", "pip", "install", "--upgrade", "playwright"], timeout=1200, check=True)
    if playwright_exe.exists():
        _run([str(playwright_exe), "install", "chromium"], timeout=1200, check=True)
        return
    main_spec = subprocess.run(
        [
            str(py),
            "-c",
            "import importlib.util; print(importlib.util.find_spec('playwright.__main__') is not None)",
        ],
        cwd=str(ROOT),
        text=True,
        capture_output=True,
        timeout=20,
        check=False,
    )
    if main_spec.returncode == 0 and main_spec.stdout.strip().lower() == "true":
        _run([str(py), "-m", "playwright", "install", "chromium"], timeout=1200, check=True)
        return
    raise RuntimeError("Playwright entrypoint is missing in .venv after dependency install.")


def ensure_config() -> None:
    if not CONFIG_TEMPLATE.exists():
        raise RuntimeError("config.template.json was not found.")
    if not SECRETS_TEMPLATE.exists():
        raise RuntimeError("config.secrets.template.json was not found.")

    created_any = False
    if not CONFIG_PATH.exists():
        shutil.copy2(CONFIG_TEMPLATE, CONFIG_PATH)
        print("[setup] Created config.json from config.template.json.", flush=True)
        created_any = True
    if not SECRETS_PATH.exists():
        shutil.copy2(SECRETS_TEMPLATE, SECRETS_PATH)
        print("[setup] Created config.secrets.json from config.secrets.template.json.", flush=True)
        created_any = True
    if created_any:
        print(
            "[setup] Fill local credentials in config.secrets.json before production. "
            "Keep config.json safe for sharing/public repos.",
            flush=True,
        )


def prepare(profile: str = "core", *, force_recreate: bool = False) -> Path:
    profile = _normalize_dep_profile(profile)
    LOCAL_RUNTIME_ROOT.mkdir(parents=True, exist_ok=True)
    print(_runtime_summary(), flush=True)
    py = ensure_venv(recreate_if_broken=True, force_recreate=force_recreate)
    _warn_if_profile_prefers_older_python(py, profile)
    install_dependencies(py, profile=profile)
    install_playwright_browser(py)
    ensure_config()
    return py


def open_text_file(path: Path) -> None:
    if not path.exists():
        print(f"[setup] File not found: {path}", flush=True)
        return
    if _is_windows():
        subprocess.Popen(["notepad", str(path)])
    elif platform.system() == "Darwin":
        subprocess.Popen(["open", str(path)])
    else:
        opener = shutil.which("xdg-open")
        if opener:
            subprocess.Popen([opener, str(path)])
        else:
            print(path.read_text(encoding="utf-8", errors="replace"))


def reset(all_outputs: bool, profile: str = "core", *, force_recreate: bool = False) -> None:
    py = prepare(profile=profile, force_recreate=force_recreate)
    args = [str(py), str(RESET_SCRIPT), "--apply", "--delete-excel-output"]
    if all_outputs:
        args.append("--wipe-all-excel")
    _run(args, timeout=600, check=True)


def run_task(profile: str = "core", *, force_recreate: bool = False) -> int:
    py = prepare(profile=profile, force_recreate=force_recreate)
    env = os.environ.copy()
    env["PLAYWRIGHT_BROWSERS_PATH"] = str(BROWSERS_DIR)
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    logs_dir = ROOT / "logs"
    logs_dir.mkdir(exist_ok=True)
    runtime_log_path = logs_dir / "task_runtime.log"
    if _is_windows():
        creationflags = 0
        creationflags |= getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
        creationflags |= getattr(subprocess, "DETACHED_PROCESS", 0)
        with open(runtime_log_path, "a", encoding="utf-8", buffering=1) as runtime_handle:
            subprocess.Popen(
                [str(py), str(TASK_SCRIPT), "--detached"],
                cwd=str(ROOT),
                env=env,
                creationflags=creationflags,
                close_fds=True,
                stdout=runtime_handle,
                stderr=runtime_handle,
            )
    else:
        with open(runtime_log_path, "a", encoding="utf-8", buffering=1) as runtime_handle:
            subprocess.Popen(
                [str(py), str(TASK_SCRIPT), "--detached"],
                cwd=str(ROOT),
                env=env,
                start_new_session=True,
                stdout=runtime_handle,
                stderr=runtime_handle,
            )
    print("[setup] Production task started detached.", flush=True)
    return 0


def _copy_tree(src: Path, dst: Path) -> None:
    def _copy2_best_effort(copy_src: str, copy_dst: str):
        try:
            return shutil.copy2(copy_src, copy_dst)
        except OSError as exc:
            if _is_windows() and getattr(exc, "winerror", None) in {32, 1224}:
                print(
                    f"[setup] Skip locked file during sync/package: {copy_dst}",
                    flush=True,
                )
                return copy_dst
            raise

    if not src.exists():
        return
    if src.is_dir():
        shutil.copytree(
            src,
            dst,
            dirs_exist_ok=True,
            copy_function=_copy2_best_effort,
        )
    else:
        dst.parent.mkdir(parents=True, exist_ok=True)
        _copy2_best_effort(str(src), str(dst))


def _remove_path(path: Path) -> None:
    """Remove local files/folders, with a Windows fallback for OneDrive placeholders."""
    if not path.exists():
        return
    try:
        if path.is_dir():
            shutil.rmtree(path, ignore_errors=False)
        else:
            path.unlink(missing_ok=True)
    except Exception:
        if _is_windows():
            safe_path = str(path).replace("'", "''")
            subprocess.run(
                [
                    "powershell",
                    "-NoProfile",
                    "-Command",
                    f"Remove-Item -LiteralPath '{safe_path}' -Recurse -Force -ErrorAction SilentlyContinue",
                ],
                cwd=str(ROOT),
                text=True,
                check=False,
            )
        else:
            shutil.rmtree(path, ignore_errors=True)

def _same_path(left: Path, right: Path) -> bool:
    try:
        return left.resolve() == right.resolve()
    except Exception:
        return str(left.absolute()).lower() == str(right.absolute()).lower()

def _aiagent_project_root() -> Path | None:
    raw = str(DEFAULT_AIAGENT_PROJECT_ROOT).strip()
    if not raw:
        return None
    return Path(os.path.expandvars(raw)).expanduser()

def _backup_sources() -> list[Path]:
    sources: list[Path] = []
    local_backup = ROOT / "backup" / "VAN_BAN_DEN"
    if local_backup.exists():
        sources.append(local_backup)

    if ROOT.parent.name.lower() == "stc_work":
        canonical_backup = ROOT.parent.parent / "backup" / "VAN_BAN_DEN"
        if canonical_backup.exists():
            sources.append(canonical_backup)

    unique: list[Path] = []
    seen: set[str] = set()
    for path in sources:
        key = str(path.resolve()).lower()
        if key not in seen:
            unique.append(path)
            seen.add(key)
    return unique


def _remove_if_exists(path: Path) -> None:
    if path.exists():
        _remove_path(path)


def _cleanup_synced_project(project_root: Path) -> None:
    _remove_if_exists(project_root / "docs" / "docs")
    _remove_if_exists(project_root / "backup" / "backup")

    duplicate_config = project_root / "config.from_running_project.json"
    active_config = project_root / "config.json"
    if duplicate_config.exists() and active_config.exists():
        try:
            if duplicate_config.read_bytes() == active_config.read_bytes():
                duplicate_config.unlink(missing_ok=True)
        except Exception:
            pass

    for name in TRANSIENT_DIR_NAMES:
        _remove_if_exists(project_root / name)


def _iter_top_level_source_files() -> list[Path]:
    items: list[Path] = []
    for item in ROOT.iterdir():
        if not item.is_file():
            continue
        if item.name in EXCLUDED_TOP_LEVEL_FILE_NAMES:
            continue
        items.append(item)
    return items

def _append_backup_log(project_root: Path, line: str) -> None:
    backup_root = project_root / "backup" / "VAN_BAN_DEN"
    backup_root.mkdir(parents=True, exist_ok=True)
    with open(backup_root / "BACKUP_LOG.md", "a", encoding="utf-8") as f:
        f.write("\n" + line.rstrip() + "\n")

def _backup_running_project_to_aiagent_project(project_root: Path, reason: str) -> Path:
    stamp = time.strftime("%d.%m.%y.%H%M")
    backup_root = project_root / "backup" / "VAN_BAN_DEN"
    snapshot = backup_root / f"{stamp}.{reason}"
    snapshot.mkdir(parents=True, exist_ok=True)

    for src in _iter_top_level_source_files():
        _copy_tree(src, snapshot / src.name)
    _copy_tree(ROOT / "docs", snapshot / "docs")

    _append_backup_log(
        project_root,
        f"- {stamp} {reason}: Snapshot of running project before portable packaging/sync.",
    )
    print(f"[setup] Project backup snapshot: {snapshot}", flush=True)
    return snapshot

def _sync_running_project_to_aiagent_project(project_root: Path) -> None:
    project_root.mkdir(parents=True, exist_ok=True)
    print(f"[setup] Sync running project into AIAGENT-PROJECT: {project_root}", flush=True)

    for src in _iter_top_level_source_files():
        _copy_tree(src, project_root / src.name)

    for dirname in SYNC_SOURCE_DIRS:
        _copy_tree(ROOT / dirname, project_root / dirname)

    _cleanup_synced_project(project_root)

    _append_backup_log(
        project_root,
        f"- {time.strftime('%d.%m.%y.%H%M')} sync_running_project: Mirrored source, docs, runtime, browser cache, venv, logs, outputs, and backups.",
    )

def _package_from_aiagent_project(project_root: Path) -> Path:
    bootstrap = project_root / "portable_setup.py"
    if not bootstrap.exists():
        raise RuntimeError(f"portable_setup.py not found in AIAGENT-PROJECT: {bootstrap}")

    env = os.environ.copy()
    env["STC_AIAGENT_PROJECT_ROOT"] = str(project_root)
    proc = subprocess.run(
        [sys.executable, str(bootstrap), "package"],
        cwd=str(project_root),
        text=True,
        env=env,
        check=False,
    )
    if proc.returncode != 0:
        raise RuntimeError(f"AIAGENT-PROJECT package failed with exit code {proc.returncode}")

    portable_dir = project_root / "portable_build"
    zips = sorted(portable_dir.glob("*.zip"), key=lambda p: p.stat().st_mtime, reverse=True)
    if not zips:
        raise RuntimeError(f"AIAGENT-PROJECT package finished but no zip was found in {portable_dir}")
    return zips[0]


def sync_project() -> Path:
    project_root = _aiagent_project_root()
    if project_root is None:
        raise RuntimeError("STC_AIAGENT_PROJECT_ROOT is empty; cannot sync portable project.")
    if _same_path(ROOT, project_root):
        print(f"[setup] Sync skipped: already running inside portable root {project_root}", flush=True)
        return project_root
    _backup_running_project_to_aiagent_project(project_root, "before_manual_sync")
    _sync_running_project_to_aiagent_project(project_root)
    print(f"[setup] Sync complete: {project_root}", flush=True)
    return project_root


def _clean_portable_output() -> None:
    """Keep portable output unambiguous: one package per build."""
    PORTABLE_DIR.mkdir(exist_ok=True)
    for item in PORTABLE_DIR.iterdir():
        _remove_path(item)


def backup_project() -> Path:
    project_root = _aiagent_project_root() or ROOT
    if not _same_path(ROOT, project_root):
        _backup_running_project_to_aiagent_project(project_root, "manual_running_project_backup")
        _sync_running_project_to_aiagent_project(project_root)
        return project_root / "backup" / "VAN_BAN_DEN"
    return _backup_running_project_to_aiagent_project(project_root, "manual_project_backup")

def package_bundle(profile: str = "core", *, force_recreate: bool = False) -> Path:
    profile = _normalize_dep_profile(profile)
    project_root = _aiagent_project_root()
    if project_root and not _same_path(ROOT, project_root):
        _backup_running_project_to_aiagent_project(project_root, "before_delegate_package")
        _sync_running_project_to_aiagent_project(project_root)
        zip_path = _package_from_aiagent_project(project_root)
        print(f"[setup] Portable zip created from AIAGENT-PROJECT: {zip_path}", flush=True)
        return zip_path

    _backup_running_project_to_aiagent_project(ROOT, "before_package")
    py = prepare(profile=profile, force_recreate=force_recreate)
    _clean_portable_output()
    stamp = time.strftime("%Y%m%d_%H%M%S")
    bundle_root = PORTABLE_DIR / f"AIAGENT_PROJECT_STC_VBDEN_FULL_{stamp}"
    bundle_root.mkdir(parents=True)

    for src in _iter_top_level_source_files():
        _copy_tree(src, bundle_root / src.name)
    _copy_tree(ROOT / "docs", bundle_root / "docs")
    _copy_tree(ROOT / ".browser_state", bundle_root / ".browser_state")
    _copy_tree(ROOT / "backup", bundle_root / "backup")
    _copy_tree(ROOT / "logs", bundle_root / "logs")
    _copy_tree(ROOT / "processed", bundle_root / "processed")
    _copy_tree(ROOT / "stable_point", bundle_root / "stable_point")
    browser_cache_included = False
    if BROWSERS_DIR.exists() and any(BROWSERS_DIR.iterdir()):
        _copy_tree(BROWSERS_DIR, bundle_root / ".ms-playwright")
        browser_cache_included = True
    venv_included = False
    include_venv = os.environ.get("STC_INCLUDE_PORTABLE_VENV", "1") != "0"
    if include_venv and VENV_DIR.exists() and _venv_python().exists():
        _copy_tree(VENV_DIR, bundle_root / ".venv")
        venv_included = True

    wheelhouse = bundle_root / "wheelhouse"
    wheelhouse.mkdir(exist_ok=True)
    copied_wheels = 0
    if WHEELHOUSE_DIR.exists():
        for wheel in WHEELHOUSE_DIR.glob("*.whl"):
            shutil.copy2(wheel, wheelhouse / wheel.name)
            copied_wheels += 1
    skip_wheels = os.environ.get("STC_PREFETCH_WHEELS") == "0"
    prefetch_wheels = not skip_wheels and copied_wheels == 0
    req_file = _requirements_file(profile)
    if prefetch_wheels and req_file.exists():
        proc = _run(
            [
                str(py),
                "-m",
                "pip",
                "download",
                "--only-binary=:all:",
                "--dest",
                str(wheelhouse),
                "-r",
                str(req_file),
            ],
            timeout=1200,
        )
        if proc.returncode != 0:
            print("[setup] Wheel prefetch failed; bundle can still install online on target PC.", flush=True)

    if any(wheelhouse.glob("*.whl")):
        (wheelhouse / "README.txt").write_text(
            "Offline wheel cache for the portable bundle.\n"
            "TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat/setup.sh will prefer these wheels before falling back to online install.\n",
            encoding="utf-8",
        )
    else:
        (wheelhouse / "README.txt").write_text(
            "Wheelhouse is empty in this build.\n"
            "TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat/setup.sh will install Python packages online into .venv on the target machine.\n"
            "Set STC_PREFETCH_WHEELS=1 before packaging if you want to pre-download wheels.\n",
            encoding="utf-8",
        )

    (bundle_root / "run_portable.bat").write_text(
        "@echo off\r\n"
        "setlocal EnableExtensions\r\n"
        "cd /d \"%~dp0\"\r\n"
        "if exist \".venv\\Scripts\\python.exe\" (\r\n"
        "  set \"PLAYWRIGHT_BROWSERS_PATH=%~dp0.ms-playwright\"\r\n"
        "  set \"PYTHONUTF8=1\"\r\n"
        "  set \"PYTHONIOENCODING=utf-8\"\r\n"
        "  \".venv\\Scripts\\python.exe\" \"daily_task_vb_den.py\" --detached\r\n"
        ") else (\r\n"
        "  call TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat run\r\n"
        ")\r\n"
        "endlocal\r\n",
        encoding="utf-8",
    )
    (bundle_root / "run_portable.sh").write_text(
        "#!/usr/bin/env bash\n"
        "set -euo pipefail\n"
        "cd \"$(dirname \"$0\")\"\n"
        "if [ -x \".venv/bin/python\" ]; then\n"
        "  export PLAYWRIGHT_BROWSERS_PATH=\"$PWD/.ms-playwright\"\n"
        "  export PYTHONUTF8=1\n"
        "  export PYTHONIOENCODING=utf-8\n"
        "  exec ./.venv/bin/python ./daily_task_vb_den.py --detached\n"
        "else\n"
        "  exec bash ./setup.sh run\n"
        "fi\n",
        encoding="utf-8",
    )

    readme = bundle_root / "PORTABLE_README.txt"
    readme.write_text(
        "\n".join(
            [
                "STC VB Den portable bundle",
                f"Created: {stamp}",
                "Quick run on Windows: run_portable.bat",
                "Quick run on macOS/Linux: bash run_portable.sh",
                "Windows: TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat prepare, TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat run",
                "Windows OCR/PDF profiles: TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat prepare --profile pdf|ocr|advanced",
                "macOS/Linux: bash setup.sh prepare, bash setup.sh run",
                "Default run creates/repairs .venv, installs packages, installs Playwright Chromium, then starts detached.",
                f"Dependency profile in this bundle: {profile}",
                f"Bundled venv included: {venv_included} (same-OS/runtime expectation applies).",
                "The shared config is config.json and local secrets stay in config.secrets.json beside daily_task_vb_di.py in this bundle.",
                f"Windows Playwright browser cache included: {browser_cache_included}",
                "macOS/Linux will download their own Playwright browser on first prepare/run.",
                "Output artifacts are generated under VBSTC_PORTAL.",
                "Project backups are included under backup/VAN_BAN_DEN.",
            ]
        )
        + "\n",
        encoding="utf-8",
    )

    manifest = {
        "bundle_root": str(bundle_root),
        "zip_path": str(PORTABLE_DIR / f"{bundle_root.name}.zip"),
        "created": stamp,
        "project": "STC_VB_DEN",
        "portable_profile": "full",
        "dependency_profile": profile,
        "os": platform.platform(),
        "python": str(py),
        "task_script": str(bundle_root / TASK_SCRIPT.name),
        "active_config": str(bundle_root / "config.json"),
        "active_secrets_config": str(bundle_root / "config.secrets.json"),
        "docs_entry": str(bundle_root / "docs" / DOC_PATH.name),
        "default_sync_root": str(_aiagent_project_root() or ROOT),
        "browser_cache_included": browser_cache_included,
        "venv_included": venv_included,
        "wheelhouse_prefetch": prefetch_wheels,
        "package_policy": "single zip output; staging folder removed after archive",
        "backup_policy": "backup/VAN_BAN_DEN included in portable bundle",
        "commands": ["prepare", "run", "sync", "backup", "package", "reset", "reset-all", "config", "docs"],
    }
    (bundle_root / "portable_manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    zip_path = PORTABLE_DIR / f"{bundle_root.name}.zip"
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for path in bundle_root.rglob("*"):
            zf.write(path, path.relative_to(bundle_root.parent))
    _remove_path(bundle_root)
    _remove_path(LOCAL_TEMP)
    print(f"[setup] Portable staging removed after archive: {bundle_root}", flush=True)
    print(f"[setup] Portable zip: {zip_path}", flush=True)
    return zip_path


def main() -> int:
    parser = argparse.ArgumentParser(description="STC VB Den portable setup")
    parser.add_argument(
        "command",
        nargs="?",
        default="run",
        choices=["prepare", "run", "sync", "reset", "reset-all", "backup", "package", "config", "docs"],
    )
    parser.add_argument(
        "--profile",
        default=os.environ.get("STC_DEP_PROFILE", "core"),
        choices=sorted(REQ_FILES.keys()),
        help="Dependency profile to install/use: core, pdf, ocr, advanced.",
    )
    parser.add_argument(
        "--recreate-venv",
        action="store_true",
        help="Force rebuilding .venv before install. Useful when switching to OCR/PDF profiles.",
    )
    args = parser.parse_args()

    if args.command == "prepare":
        prepare(profile=args.profile, force_recreate=args.recreate_venv)
        print("[setup] Environment ready.", flush=True)
    elif args.command == "run":
        return run_task(profile=args.profile, force_recreate=args.recreate_venv)
    elif args.command == "sync":
        sync_project()
    elif args.command == "reset":
        reset(all_outputs=False, profile=args.profile, force_recreate=args.recreate_venv)
    elif args.command == "reset-all":
        reset(all_outputs=True, profile=args.profile, force_recreate=args.recreate_venv)
    elif args.command == "backup":
        backup_project()
    elif args.command == "package":
        package_bundle(profile=args.profile, force_recreate=args.recreate_venv)
    elif args.command == "config":
        ensure_config()
        open_text_file(CONFIG_PATH)
        open_text_file(SECRETS_PATH)
    elif args.command == "docs":
        open_text_file(DOC_PATH)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
