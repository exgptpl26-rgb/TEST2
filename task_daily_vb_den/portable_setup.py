# -*- coding: utf-8 -*-
"""Cross-platform setup/packaging launcher for STC VB Den.

This is the single source of truth for Windows, macOS, and Linux setup.
Shell wrappers (`setup.bat`, `setup.sh`) only find a Python interpreter and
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
VENV_DIR = ROOT / ".venv"
REQ_FILE = ROOT / "requirements.txt"
REQ_FILES = {
    "core": ROOT / "requirements.txt",
    "pdf": ROOT / "requirements-pdf.txt",
    "ocr": ROOT / "requirements-ocr.txt",
    "advanced": ROOT / "requirements-ocr-advanced.txt",
    "headroom": ROOT / "requirements-headroom.txt",
}
PROFILE_IMPORT_SPECS = {
    "core": ["pandas", "openpyxl", "playwright"],
    "pdf": ["pandas", "openpyxl", "playwright", "pypdf", "docx", "cryptography", "fitz", "pdfplumber", "pymupdf4llm", "markitdown"],
    "ocr": ["pandas", "openpyxl", "playwright", "pypdf", "docx", "cryptography", "fitz", "pdfplumber", "pymupdf4llm", "markitdown", "pytesseract", "ocrmypdf"],
    "advanced": ["pandas", "openpyxl", "playwright", "pypdf", "docx", "cryptography", "fitz", "pdfplumber", "pymupdf4llm", "markitdown", "pytesseract", "ocrmypdf", "paddleocr"],
    "headroom": ["pandas", "openpyxl", "playwright", "headroom"],
}
WHEELHOUSE_DIR = ROOT / "wheelhouse"
PORTABLE_DIR = ROOT / "portable_build"
LOCAL_TEMP = ROOT / ".tmp"
BROWSERS_DIR = ROOT / ".ms-playwright"
TASK_SCRIPT = ROOT / "daily_task_vb_den.py"
RESET_SCRIPT = ROOT / "reset_task_test.py"
OCR_SCAN_SCRIPT = ROOT / "ocr_pdf_scan.py"
OCR_SYSTEM_SCRIPT = ROOT / "setup_ocr_system.py"
HEADROOM_CORE_SCRIPT = ROOT / "headroom_core.py"
CONFIG_PATH = ROOT / "config.json"
CONFIG_TEMPLATE = ROOT / "config.template.json"
PRIVATE_CONFIG_PATH = ROOT / "config.private.json"
PRIVATE_CONFIG_TEMPLATE = ROOT / "config.private.template.json"
DOC_PATH = ROOT / "docs" / "STC_VB_DEN_PORTABLE_FULL.md"
RUNTIME_MANIFEST_PATH = ROOT / "machine_runtime_manifest.json"
DEFAULT_AIAGENT_PROJECT_ROOT = Path(
    os.environ.get(
        "STC_AIAGENT_PROJECT_ROOT",
        r"C:\Users\VAIAGENT\OneDrive\Documents\AIAGENT-PROJECT\VPDT Project\task_daily_vb_den",
    )
).expanduser()

PORTABLE_SOURCE_FILES = [
    "daily_task_vb_den.py",
    "stc_progress_monitor.py",
    "utils.py",
    "behavior_telemetry.py",
    "backup_policy.py",
    "dependency_doctor.py",
    "headroom_core.py",
    "portable_setup.py",
    "reset_task_test.py",
    "setup.bat",
    "setup.sh",
    "requirements.txt",
    "requirements-pdf.txt",
    "requirements-ocr.txt",
    "requirements-ocr-advanced.txt",
    "requirements-headroom.txt",
    "runtime_rules.jsonc",
    "config.json",
    "config.private.template.json",
    "config.from_running_project.json",
    "config.template.json",
    "AGENT.md",
    "HANDOFF_LATEST.md",
    "SKILL.md",
    "runtime_rules.txt",
    # OCR / PDF batch scanner (separate phase from portal scrape)
    "ocr_pdf_scan.py",
    "setup_ocr_system.py",
    # OCR system config (written by setup_ocr_system.py at install time; included if present)
    "ocr_system_config.json",
]

SYNC_SOURCE_DIRS = [
    "launchers",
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
            "[setup] Note: OCR/PDF profiles on Windows need broad wheel coverage. "
            "PaddlePaddle/PaddleOCR 3.x currently needs Python 3.13 or older. "
            "If advanced OCR install fails, rebuild the environment on Python 3.13.",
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


def _common_windows_python_probe_paths() -> list[Path]:
    if not _is_windows():
        return []
    patterns = (
        "Programs\\Python\\Python3*\\python.exe",
        "Programs\\Python\\Python*\\python.exe",
        "Python3*\\python.exe",
        "Python*\\python.exe",
    )
    roots = [
        os.environ.get("LOCALAPPDATA", ""),
        os.environ.get("ProgramFiles", ""),
        os.environ.get("ProgramFiles(x86)", ""),
        os.environ.get("USERPROFILE", ""),
    ]
    out: list[Path] = []
    for raw in roots:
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
    if shutil.which("py"):
        # Prefer standard CPython with the widest current binary-wheel coverage first.
        out.extend([["py", "-3.11"], ["py", "-3.12"], ["py", "-3.13"], ["py", "-3.14"], ["py", "-3"], ["py", "-3.14t"]])
    for name in ("python3", "python"):
        if shutil.which(name):
            out.append([name])
    out.append([sys.executable])
    for path in _common_windows_python_probe_paths():
        out.append([str(path)])
    for path in _extra_python_probe_paths():
        out.append([str(path)])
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
    try:
        proc = subprocess.run(
            [
                str(py),
                "-c",
                (
                    "import importlib; "
                    f"required={modules!r}; "
                    "[importlib.import_module(name) for name in required]; "
                    "import pip; "
                    "import playwright; "
                    "print('runtime-ok')"
                ),
            ],
            cwd=str(ROOT),
            text=True,
            capture_output=True,
            timeout=45,
            check=False,
        )
    except Exception:
        return False
    return proc.returncode == 0


def _venv_launcher_metadata_valid() -> bool:
    cfg = VENV_DIR / "pyvenv.cfg"
    if not cfg.exists():
        return True
    try:
        raw = cfg.read_text(encoding="utf-8", errors="replace")
    except Exception:
        return False
    for line in raw.splitlines():
        if "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip().lower()
        value = value.strip()
        if key in {"home", "executable"} and value:
            if not Path(value).exists():
                return False
    return True


def _runtime_manifest_payload(py: Path) -> dict:
    version = _python_minor_version(py)
    return {
        "schema": 1,
        "platform": platform.platform(),
        "python_version": f"{version[0]}.{version[1]}" if version else "",
        "python_executable": str(py),
        "venv_dir": str(VENV_DIR),
        "playwright_browsers_path": str(BROWSERS_DIR),
        "computer_name": os.environ.get("COMPUTERNAME", "") or os.environ.get("HOSTNAME", ""),
    }


def _load_runtime_manifest() -> dict:
    if not RUNTIME_MANIFEST_PATH.exists():
        return {}
    try:
        payload = json.loads(RUNTIME_MANIFEST_PATH.read_text(encoding="utf-8"))
        return payload if isinstance(payload, dict) else {}
    except Exception:
        return {}


def _save_runtime_manifest(py: Path) -> None:
    payload = _runtime_manifest_payload(py)
    RUNTIME_MANIFEST_PATH.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def _runtime_manifest_matches_machine(py: Path) -> bool:
    payload = _load_runtime_manifest()
    if not payload:
        return True
    current = _runtime_manifest_payload(py)
    keys = ("platform", "python_version")
    if not all(str(payload.get(key, "")).strip() == str(current.get(key, "")).strip() for key in keys):
        return False
    recorded_py = str(payload.get("python_executable", "")).strip()
    if recorded_py and not Path(recorded_py).exists():
        return False
    return True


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
    if shutil.which("py"):
        candidates.extend([["py", "-3.11"], ["py", "-3.12"], ["py", "-3.13"], ["py", "-3.14"]])
    candidates.extend([[str(path)] for path in _common_windows_python_probe_paths()])
    candidates.extend([[str(path)] for path in _extra_python_probe_paths()])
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


def _move_aside_runtime_dir(path: Path, label: str) -> Path | None:
    if not path.exists():
        return None
    stamp = time.strftime("%Y%m%d-%H%M%S")
    target = ROOT / f"{path.name}.{label}.{stamp}"
    try:
        path.replace(target)
        return target
    except Exception:
        return None


def ensure_venv(*, recreate_if_broken: bool = False, force_recreate: bool = False) -> Path:
    py = _venv_python()
    if py.exists():
        should_recreate = bool(force_recreate)
        if recreate_if_broken and not should_recreate and not _venv_launcher_metadata_valid():
            should_recreate = True
            print("[setup] Existing .venv points to a missing base Python; rebuilding local .venv.", flush=True)
        elif recreate_if_broken and not should_recreate and not _verify_runtime(py):
            should_recreate = True
            print("[setup] Existing .venv failed runtime verification; rebuilding.", flush=True)
        elif recreate_if_broken and not should_recreate and not _runtime_manifest_matches_machine(py):
            should_recreate = True
            print("[setup] Existing .venv looks like it came from another machine/runtime; rebuilding local .venv.", flush=True)
        elif not should_recreate and _is_windows() and _python_is_free_threaded(py):
            preferred = _best_non_free_threaded_python()
            if preferred:
                print(
                    "[setup] Existing .venv uses free-threaded Python; recreating with standard CPython for better stability.",
                    flush=True,
                )
                should_recreate = True
        if not should_recreate:
            _save_runtime_manifest(py)
            print("[setup] Reusing existing local .venv.", flush=True)
            return py
        if _running_inside_target_venv(py):
            raise RuntimeError(
                "Cannot recreate .venv while portable_setup.py is running from that same .venv. "
                "Rerun via setup.bat/setup.sh or a system Python with --recreate-venv."
            )

    if py.exists():
        print("[setup] Recreating .venv.", flush=True)
        _remove_path(VENV_DIR)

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

            _remove_path(VENV_DIR)
            proc = _run(base_cmd + ["-m", "venv", str(VENV_DIR)], timeout=180)
            if proc.returncode == 0 and py.exists():
                _save_runtime_manifest(py)
                return py
            errors.append(f"{' '.join(base_cmd)}: normal venv failed")

            _remove_path(VENV_DIR)
            fallback_proc = _run(
                base_cmd + ["-m", "venv", "--system-site-packages", "--without-pip", str(VENV_DIR)],
                timeout=180,
            )
            if fallback_proc.returncode == 0 and py.exists() and _verify_runtime(py):
                print(
                    "[setup] Using .venv with system-site-packages because ensurepip is blocked on this PC.",
                    flush=True,
                )
                _save_runtime_manifest(py)
                return py
            errors.append(f"{' '.join(base_cmd)}: system-site fallback failed")

        raise RuntimeError("Could not create a usable .venv. " + " | ".join(errors[-6:]))

    return _venv_python()


def install_dependencies(py: Path, profile: str = "core") -> None:
    profile = _normalize_dep_profile(profile)
    if _verify_runtime(py, profile):
        print("[setup] Python packages already OK in .venv.", flush=True)
        _save_runtime_manifest(py)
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
    _save_runtime_manifest(py)


def install_playwright_browser(py: Path) -> None:
    def _chromium_cached() -> bool:
        if not BROWSERS_DIR.exists():
            return False
        for pattern in ("chromium-*", "chromium_headless_shell-*"):
            if any(BROWSERS_DIR.glob(pattern)):
                return True
        return False

    playwright_exe = py.parent / "playwright.exe"
    if not playwright_exe.exists():
        _run([str(py), "-m", "ensurepip", "--upgrade"], timeout=300)
        _run([str(py), "-m", "pip", "install", "--upgrade", "pip", "playwright"], timeout=1200)

    if _chromium_cached():
        print(f"[setup] Playwright Chromium already cached at: {BROWSERS_DIR}", flush=True)
        return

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
    if CONFIG_PATH.exists():
        if PRIVATE_CONFIG_TEMPLATE.exists() and not PRIVATE_CONFIG_PATH.exists():
            print(
                "[setup] Tip: keep secrets in config.private.json (see config.private.template.json) so config.json can stay public.",
                flush=True,
            )
        return
    if not CONFIG_TEMPLATE.exists():
        raise RuntimeError("config.template.json was not found.")
    shutil.copy2(CONFIG_TEMPLATE, CONFIG_PATH)
    print("[setup] Created config.json from config.template.json.", flush=True)
    if PRIVATE_CONFIG_TEMPLATE.exists() and not PRIVATE_CONFIG_PATH.exists():
        print(
            "[setup] Optional private overlay: copy config.private.template.json to config.private.json and put username/password/API keys there.",
            flush=True,
        )


def repair_local_runtime(profile: str = "core", *, reason: str = "") -> Path:
    profile = _normalize_dep_profile(profile)
    py = _venv_python()
    if reason:
        print(f"[setup] Self-heal reason: {reason}", flush=True)
    if py.exists() and _running_inside_target_venv(py):
        raise RuntimeError(
            "Cannot repair .venv while portable_setup.py is running from that same .venv. "
            "Rerun via setup.bat/setup.sh or a system Python."
        )
    moved = _move_aside_runtime_dir(VENV_DIR, "broken")
    if moved:
        print(f"[setup] Moved broken local .venv aside: {moved.name}", flush=True)
    elif VENV_DIR.exists():
        print("[setup] Removing broken local .venv for self-heal repair.", flush=True)
        _remove_path(VENV_DIR)
    if RUNTIME_MANIFEST_PATH.exists():
        _remove_path(RUNTIME_MANIFEST_PATH)
    py = ensure_venv(recreate_if_broken=True, force_recreate=True)
    _warn_if_profile_prefers_older_python(py, profile)
    install_dependencies(py, profile=profile)
    install_playwright_browser(py)
    ensure_config()
    print("[setup] Local runtime repair complete.", flush=True)
    return py


def prepare(profile: str = "core", *, force_recreate: bool = False) -> Path:
    profile = _normalize_dep_profile(profile)
    try:
        py = ensure_venv(recreate_if_broken=True, force_recreate=force_recreate)
        _warn_if_profile_prefers_older_python(py, profile)
        install_dependencies(py, profile=profile)
        install_playwright_browser(py)
        ensure_config()
        return py
    except Exception as exc:
        if force_recreate:
            raise
        print(f"[setup] Prepare failed on first attempt: {exc}", flush=True)
        print(
            "[setup] Starting one self-heal cycle: rebuild local .venv, reinstall packages, and retry.",
            flush=True,
        )
        return repair_local_runtime(profile=profile, reason=str(exc))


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


def _resume_artifacts_present() -> bool:
    checkpoint_path = ROOT / "checkpoint_new_portal.json"
    progress_state_path = ROOT / "logs" / "task_progress_state.json"
    try:
        if checkpoint_path.exists():
            payload = json.loads(checkpoint_path.read_text(encoding="utf-8"))
            if isinstance(payload, dict) and payload:
                return True
    except Exception:
        pass
    try:
        if progress_state_path.exists():
            payload = json.loads(progress_state_path.read_text(encoding="utf-8"))
            if isinstance(payload, dict) and payload:
                return True
    except Exception:
        pass
    return False


def _open_runtime_log_handle(logs_dir: Path) -> tuple[object, Path, bool]:
    primary_path = logs_dir / "task_runtime.log"
    try:
        return open(primary_path, "a", encoding="utf-8", buffering=1), primary_path, False
    except PermissionError:
        fallback_name = f"task_runtime.{time.strftime('%Y%m%d-%H%M%S')}.log"
        fallback_path = logs_dir / fallback_name
        return open(fallback_path, "a", encoding="utf-8", buffering=1), fallback_path, True


def run_task(
    profile: str = "core",
    *,
    force_recreate: bool = False,
    live_monitor: bool = False,
) -> int:
    py = prepare(profile=profile, force_recreate=force_recreate)
    env = os.environ.copy()
    env["PLAYWRIGHT_BROWSERS_PATH"] = str(BROWSERS_DIR)
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONNOUSERSITE"] = "1"
    # Detached runs should be low-noise by default: log optional prompts/notices
    # instead of spawning extra helper windows.
    env["STC_POPUP_MODE"] = "log_only"
    if not any(
        str(env.get(key, "")).strip()
        for key in ("STC_MODE", "STC_MODES", "STC_SCRAPE_MODE", "STC_SCRAPE_EXPORT_MODE", "STC_RUN_MODE")
    ):
        env["STC_MODE"] = "resume"
    if live_monitor:
        env["STC_DETACHED_LIVE_MONITOR"] = "1"
        env["STC_PROGRESS_MONITOR_MODE"] = "0"
        env["STC_FORCE_HEADLESS"] = "0"
    else:
        env["STC_DETACHED_LIVE_MONITOR"] = "0"
        env["STC_PROGRESS_MONITOR_MODE"] = "0"
        env["STC_FORCE_HEADLESS"] = "1"
    logs_dir = ROOT / "logs"
    logs_dir.mkdir(exist_ok=True)
    runtime_handle, runtime_log_path, used_fallback_log = _open_runtime_log_handle(logs_dir)
    task_args = [str(py), str(TASK_SCRIPT), "--detached"]
    if live_monitor:
        task_args.append("--live-monitor")
    if env.get("STC_MODE") == "resume":
        if _resume_artifacts_present():
            print("[setup] Detached run will prefer resume from local checkpoint/state if valid.", flush=True)
        else:
            print("[setup] No usable local resume state detected; detached run will fall back to normal continue mode.", flush=True)
    if _is_windows():
        creationflags = 0
        creationflags |= getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
        creationflags |= getattr(subprocess, "DETACHED_PROCESS", 0)
        with runtime_handle:
            subprocess.Popen(
                task_args,
                cwd=str(ROOT),
                env=env,
                creationflags=creationflags,
                close_fds=True,
                stdout=runtime_handle,
                stderr=runtime_handle,
            )
    else:
        with runtime_handle:
            subprocess.Popen(
                task_args,
                cwd=str(ROOT),
                env=env,
                start_new_session=True,
                stdout=runtime_handle,
                stderr=runtime_handle,
            )
    if used_fallback_log:
        print(f"[setup] Default runtime log was busy; using fallback log: {runtime_log_path}", flush=True)
    if live_monitor:
        print("[setup] Detached watch task started (visible browser, no separate progress window; Control Center reads live state).", flush=True)
    else:
        print("[setup] Production task started detached.", flush=True)
    return 0


def run_ocr_setup(mode: str = "core") -> int:
    mode = str(mode or "core").strip().lower()
    if not OCR_SYSTEM_SCRIPT.exists():
        raise RuntimeError(f"OCR system script not found: {OCR_SYSTEM_SCRIPT}")

    if mode in {"core", "advanced"}:
        prepare(profile="ocr")

    cmd = [sys.executable, str(OCR_SYSTEM_SCRIPT)]
    if mode == "advanced":
        cmd.append("--advanced")
    elif mode == "paddle-only":
        cmd.append("--paddle-only")
    elif mode == "check":
        cmd.append("--check-only")

    result = _run(cmd, timeout=3600)
    if mode != "paddle-only" and mode != "check":
        _run([sys.executable, str(OCR_SYSTEM_SCRIPT), "--check-only"], timeout=600)
    return result.returncode


def _has_any_flag(args: list[str], *flags: str) -> bool:
    wanted = {flag.lower() for flag in flags}
    return any(str(arg).lower() in wanted for arg in args)


def _default_ocr_input_arg() -> list[str]:
    if not CONFIG_PATH.exists():
        return []
    try:
        config = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    except Exception:
        return []
    input_root = str(config.get("output_root", "")).strip()
    if not input_root:
        return []
    input_path = Path(input_root)
    if not input_path.exists():
        return []
    return ["--input", str(input_path)]


def run_ocr_scan(profile: str = "ocr", scan_args: list[str] | None = None) -> int:
    if not OCR_SCAN_SCRIPT.exists():
        raise RuntimeError(f"OCR scan script not found: {OCR_SCAN_SCRIPT}")

    scan_args = list(scan_args or [])
    py = prepare(profile=profile)

    if not _has_any_flag(scan_args, "--output", "-o"):
        scan_args.extend(["--output", str(os.environ.get("OCR_OUTPUT", ROOT / "ocr_output"))])
    if not _has_any_flag(scan_args, "--input", "-i"):
        scan_args.extend(_default_ocr_input_arg())

    cmd = [str(py), str(OCR_SCAN_SCRIPT), *scan_args]
    if not _has_any_flag(scan_args, "--input", "-i", "--help", "-h"):
        raise RuntimeError("OCR scan requires --input or config.json output_root.")
    return _run(cmd, timeout=7200).returncode


def _headroom_executable(py: Path) -> Path:
    if _is_windows():
        return py.parent / "headroom.exe"
    return py.parent / "headroom"


def run_headroom_setup(profile: str = "headroom", *, force_recreate: bool = False) -> int:
    py = prepare(profile=profile, force_recreate=force_recreate)
    exe = _headroom_executable(py)
    if exe.exists():
        return _run([str(exe), "--help"], timeout=120).returncode
    return _run([str(py), "-m", "headroom", "--help"], timeout=120).returncode


def run_headroom_check(profile: str = "headroom", *, force_recreate: bool = False) -> int:
    py = prepare(profile=profile, force_recreate=force_recreate)
    return _run(
        [
            str(py),
            "-c",
            "import headroom; print('headroom-ok')",
        ],
        timeout=60,
    ).returncode


def run_headroom_proxy(
    profile: str = "headroom",
    *,
    force_recreate: bool = False,
    port: str | None = None,
) -> int:
    py = prepare(profile=profile, force_recreate=force_recreate)
    exe = _headroom_executable(py)
    selected_port = str(port or os.environ.get("HEADROOM_PORT", "8787")).strip() or "8787"
    cmd = [str(exe), "proxy", "--port", selected_port] if exe.exists() else [str(py), "-m", "headroom", "proxy", "--port", selected_port]
    return _run(cmd, timeout=3600).returncode


def build_headroom_context(
    *,
    force_recreate: bool = False,
    context_args: list[str] | None = None,
) -> int:
    if not HEADROOM_CORE_SCRIPT.exists():
        raise RuntimeError(f"Headroom core script not found: {HEADROOM_CORE_SCRIPT}")
    py = ensure_venv(recreate_if_broken=True, force_recreate=force_recreate)
    return _run([str(py), str(HEADROOM_CORE_SCRIPT), *(context_args or [])], timeout=300).returncode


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
        f"- {time.strftime('%d.%m.%y.%H%M')} sync_running_project: Mirrored source, docs, shared project state, logs, outputs, and backups. Machine-local venv/browser cache excluded by default.",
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
    _copy_tree(ROOT / "launchers", bundle_root / "launchers")
    _copy_tree(ROOT / ".browser_state", bundle_root / ".browser_state")
    _copy_tree(ROOT / "backup", bundle_root / "backup")
    _copy_tree(ROOT / "logs", bundle_root / "logs")
    _copy_tree(ROOT / "processed", bundle_root / "processed")
    _copy_tree(ROOT / "stable_point", bundle_root / "stable_point")
    include_browser_cache = os.environ.get("STC_INCLUDE_PORTABLE_BROWSER_CACHE", "0") == "1"
    browser_cache_included = False
    if include_browser_cache and BROWSERS_DIR.exists() and any(BROWSERS_DIR.iterdir()):
        _copy_tree(BROWSERS_DIR, bundle_root / ".ms-playwright")
        browser_cache_included = True
    venv_included = False
    include_venv = os.environ.get("STC_INCLUDE_PORTABLE_VENV", "0") == "1"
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
            "setup.bat/setup.sh will prefer these wheels before falling back to online install.\n",
            encoding="utf-8",
        )
    else:
        (wheelhouse / "README.txt").write_text(
            "Wheelhouse is empty in this build.\n"
            "setup.bat/setup.sh will install Python packages online into .venv on the target machine.\n"
            "Set STC_PREFETCH_WHEELS=1 before packaging if you want to pre-download wheels.\n",
            encoding="utf-8",
        )

    (bundle_root / "run_portable.bat").write_text(
        "@echo off\r\n"
        "setlocal EnableExtensions\r\n"
        "cd /d \"%~dp0\"\r\n"
        "call setup.bat run\r\n"
        "endlocal\r\n",
        encoding="utf-8",
    )
    (bundle_root / "run_portable.sh").write_text(
        "#!/usr/bin/env bash\n"
        "set -euo pipefail\n"
        "cd \"$(dirname \"$0\")\"\n"
        "exec bash ./setup.sh run\n",
        encoding="utf-8",
    )

    readme = bundle_root / "PORTABLE_README.txt"
    readme.write_text(
        "\n".join(
            [
                "STC VB Den portable bundle",
                f"Created: {stamp}",
                "Quick run on Windows: launchers\\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat or launchers\\TASK DAILY VB DEN - CLASSIC RUN.08.06.26.bat or run_portable.bat",
                "Quick run on macOS/Linux: bash run_portable.sh",
                "Windows: setup.bat prepare, setup.bat run",
                "Windows repair: setup.bat repair",
                "Windows OCR/PDF profiles: setup.bat prepare --profile pdf|ocr|advanced",
                "macOS/Linux: bash setup.sh prepare, bash setup.sh run",
                "Portable launchers always call setup first so stale or foreign-machine runtimes are repaired before execution.",
                "Default run creates/repairs a machine-local .venv inside this bundle, installs packages, installs Playwright Chromium, then starts detached.",
                f"Dependency profile in this bundle: {profile}",
                f"Bundled venv included: {venv_included} (default is False for cross-machine portability).",
                "The active config is always config.json located beside daily_task_vb_den.py in this bundle.",
                f"Windows Playwright browser cache included: {browser_cache_included} (default is False for cross-machine portability).",
                "Each target machine should run setup.bat/setup.sh so the bundle gets its own local .venv and browser runtime.",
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
        "docs_entry": str(bundle_root / "docs" / DOC_PATH.name),
        "default_sync_root": str(_aiagent_project_root() or ROOT),
        "browser_cache_included": browser_cache_included,
        "venv_included": venv_included,
        "wheelhouse_prefetch": prefetch_wheels,
        "package_policy": "single zip output; staging folder removed after archive",
        "backup_policy": "backup/VAN_BAN_DEN included in portable bundle",
        "commands": [
            "prepare",
            "repair",
            "run",
            "watch",
            "run-watch",
            "sync",
            "backup",
            "package",
            "reset",
            "reset-all",
            "config",
            "docs",
            "headroom-context",
            "headroom-setup",
            "headroom-check",
            "headroom-proxy",
            "ocr-setup",
            "ocr-setup-advanced",
            "ocr-setup-paddle-only",
            "ocr-check",
            "ocr-scan",
        ],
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
    raw_args = sys.argv[1:]
    if raw_args and raw_args[0] == "ocr-scan" and _has_any_flag(raw_args[1:], "--help", "-h"):
        return run_ocr_scan(profile=os.environ.get("STC_DEP_PROFILE", "ocr"), scan_args=raw_args[1:])

    parser = argparse.ArgumentParser(description="STC VB Den portable setup")
    parser.add_argument(
        "command",
        nargs="?",
        default="run",
        choices=[
            "prepare",
            "repair",
            "run",
            "watch",
            "run-watch",
            "sync",
            "reset",
            "reset-all",
            "backup",
            "package",
            "config",
            "docs",
            "headroom-context",
            "headroom-setup",
            "headroom-check",
            "headroom-proxy",
            "ocr-setup",
            "ocr-setup-advanced",
            "ocr-setup-paddle-only",
            "ocr-check",
            "ocr-scan",
        ],
    )
    parser.add_argument(
        "--profile",
        default=os.environ.get("STC_DEP_PROFILE", "core"),
        choices=sorted(REQ_FILES.keys()),
        help="Dependency profile to install/use: core, pdf, ocr, advanced, headroom.",
    )
    parser.add_argument(
        "--recreate-venv",
        action="store_true",
        help="Force rebuilding .venv before install. Useful when switching to OCR/PDF profiles.",
    )
    args, extra_args = parser.parse_known_args()

    passthrough_commands = {"ocr-scan", "headroom-proxy", "headroom-context"}
    if extra_args and args.command not in passthrough_commands:
        parser.error(f"unrecognized arguments: {' '.join(extra_args)}")

    if args.command == "prepare":
        prepare(profile=args.profile, force_recreate=args.recreate_venv)
        print("[setup] Environment ready.", flush=True)
    elif args.command == "repair":
        repair_local_runtime(profile=args.profile, reason="manual repair command")
        print("[setup] Environment repaired.", flush=True)
    elif args.command == "run":
        return run_task(profile=args.profile, force_recreate=args.recreate_venv)
    elif args.command == "watch":
        return run_task(
            profile=args.profile,
            force_recreate=args.recreate_venv,
            live_monitor=True,
        )
    elif args.command == "run-watch":
        return run_task(
            profile=args.profile,
            force_recreate=args.recreate_venv,
            live_monitor=True,
        )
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
        target = PRIVATE_CONFIG_PATH if PRIVATE_CONFIG_PATH.exists() else CONFIG_PATH
        open_text_file(target)
    elif args.command == "docs":
        open_text_file(DOC_PATH)
    elif args.command == "headroom-context":
        return build_headroom_context(force_recreate=args.recreate_venv, context_args=extra_args)
    elif args.command == "headroom-setup":
        return run_headroom_setup(profile="headroom", force_recreate=args.recreate_venv)
    elif args.command == "headroom-check":
        return run_headroom_check(profile="headroom", force_recreate=args.recreate_venv)
    elif args.command == "headroom-proxy":
        port = None
        if extra_args:
            if len(extra_args) >= 2 and extra_args[0] == "--port":
                port = extra_args[1]
            elif len(extra_args) == 1:
                port = extra_args[0]
        return run_headroom_proxy(profile="headroom", force_recreate=args.recreate_venv, port=port)
    elif args.command == "ocr-setup":
        return run_ocr_setup("core")
    elif args.command == "ocr-setup-advanced":
        return run_ocr_setup("advanced")
    elif args.command == "ocr-setup-paddle-only":
        return run_ocr_setup("paddle-only")
    elif args.command == "ocr-check":
        return run_ocr_setup("check")
    elif args.command == "ocr-scan":
        return run_ocr_scan(profile=args.profile, scan_args=extra_args)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
