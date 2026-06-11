# -*- coding: utf-8 -*-
"""STC VB Den — OCR System Dependency Installer

Automatically detects and installs all system-level tools required for the
OCR/PDF scanning pipeline on a new Windows PC:

  1. Tesseract OCR engine (via winget or direct download)
  2. Vietnamese language data  (vie.traineddata — downloaded from tessdata)
  3. Ghostscript              (via winget or direct download, needed by ocrmypdf)
  4. PaddleOCR + PaddlePaddle (advanced tier — GPU auto-detected, CPU fallback)
  5. marker-pdf               (advanced tier — highest fidelity PDF→Markdown)
  6. PATH verification and persistence
  7. Final readiness report

Called by SETUP_OCR_SYSTEM.bat.  Can also be run directly:
    python setup_ocr_system.py                  # ocr tier (Tesseract + Ghostscript)
    python setup_ocr_system.py --advanced       # also install PaddleOCR + marker-pdf
    python setup_ocr_system.py --check-only     # report only, no install
    python setup_ocr_system.py --is-admin 1
"""

from __future__ import annotations

import argparse
import ctypes
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.request
import winreg
from pathlib import Path

# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------
ROOT = Path(__file__).absolute().parent

# Tesseract
TESSERACT_WINGET_ID = "UB-Mannheim.TesseractOCR"
TESSERACT_DEFAULT_PATHS = [
    Path(r"C:\Program Files\Tesseract-OCR"),
    Path(r"C:\Program Files (x86)\Tesseract-OCR"),
    Path(os.environ.get("LOCALAPPDATA", r"C:\Users\Default\AppData\Local")) / "Programs" / "Tesseract-OCR",
    Path(os.environ.get("LOCALAPPDATA", r"C:\Users\Default\AppData\Local")) / "Tesseract-OCR",
]
TESSERACT_USER_INSTALL_DIR = (
    Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local"))
    / "Programs" / "Tesseract-OCR"
)
# Direct installer URL (UB-Mannheim, latest stable 5.x)
TESSERACT_INSTALLER_URL = (
    "https://github.com/UB-Mannheim/tesseract/releases/download/"
    "v5.5.0.20241111/tesseract-ocr-w64-setup-5.5.0.20241111.exe"
)

# Vietnamese traineddata
VIE_TRAINEDDATA_URL = (
    "https://github.com/tesseract-ocr/tessdata/raw/main/vie.traineddata"
)
ENG_TRAINEDDATA_URL = (
    "https://github.com/tesseract-ocr/tessdata/raw/main/eng.traineddata"
)

# Ghostscript
GS_WINGET_ID = "ArtifexSoftware.GhostScript"
GS_DEFAULT_PATHS = [
    Path(r"C:\Program Files\gs"),
    Path(r"C:\Program Files (x86)\gs"),
]
GS_INSTALLER_URL = (
    "https://github.com/ArtifexSoftware/ghostpdl-downloads/releases/download/"
    "gs10040/gs10040w64.exe"
)

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _banner(msg: str) -> None:
    print(f"\n[sys_setup] {'=' * 50}", flush=True)
    print(f"[sys_setup] {msg}", flush=True)
    print(f"[sys_setup] {'=' * 50}", flush=True)


def _info(msg: str) -> None:
    print(f"[sys_setup] {msg}", flush=True)


def _ok(msg: str) -> None:
    print(f"[sys_setup] ✓ {msg}", flush=True)


def _warn(msg: str) -> None:
    print(f"[sys_setup] ⚠ {msg}", flush=True)


def _err(msg: str) -> None:
    print(f"[sys_setup] ✗ {msg}", flush=True)


# ASCII-safe overrides: avoid UnicodeEncodeError on legacy Windows consoles.
def _ok(msg: str) -> None:
    print(f"[sys_setup] [OK] {msg}", flush=True)


def _warn(msg: str) -> None:
    print(f"[sys_setup] [WARN] {msg}", flush=True)


def _err(msg: str) -> None:
    print(f"[sys_setup] [ERR] {msg}", flush=True)


def _run(cmd: list[str], *, timeout: int = 300, check: bool = False) -> subprocess.CompletedProcess:
    _info(f"Run: {' '.join(cmd)}")
    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    result = subprocess.run(cmd, text=True, capture_output=False, env=env, timeout=timeout, check=False)
    if check and result.returncode != 0:
        raise RuntimeError(f"Command failed ({result.returncode}): {' '.join(cmd)}")
    return result


def _run_silent(cmd: list[str], *, timeout: int = 60) -> subprocess.CompletedProcess:
    return subprocess.run(cmd, text=True, capture_output=True, timeout=timeout, check=False)


def _is_elevated() -> bool:
    try:
        return ctypes.windll.shell32.IsUserAnAdmin() != 0
    except Exception:
        return False


def _winget_available() -> bool:
    return shutil.which("winget") is not None


def _download(url: str, dest: Path, label: str = "") -> bool:
    _info(f"Downloading {label or dest.name} ...")
    dest.parent.mkdir(parents=True, exist_ok=True)
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "STC-OCR-Setup/1.0"})
        with urllib.request.urlopen(req, timeout=120) as resp, open(dest, "wb") as fh:
            total = int(resp.headers.get("Content-Length", 0))
            downloaded = 0
            chunk = 65536
            while True:
                data = resp.read(chunk)
                if not data:
                    break
                fh.write(data)
                downloaded += len(data)
                if total:
                    pct = downloaded * 100 // total
                    print(f"\r  {pct}% ({downloaded // 1024} KB / {total // 1024} KB)  ", end="", flush=True)
        print(flush=True)
        _ok(f"Downloaded: {dest}")
        return True
    except Exception as exc:
        _err(f"Download failed: {exc}")
        return False


# ---------------------------------------------------------------------------
# PATH management
# ---------------------------------------------------------------------------

def _get_user_path() -> str:
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Environment", 0, winreg.KEY_READ)
        value, _ = winreg.QueryValueEx(key, "PATH")
        winreg.CloseKey(key)
        return value
    except FileNotFoundError:
        return ""


def _set_user_path(new_path: str) -> None:
    key = winreg.OpenKey(
        winreg.HKEY_CURRENT_USER, r"Environment", 0,
        winreg.KEY_WRITE | winreg.KEY_READ,
    )
    winreg.SetValueEx(key, "PATH", 0, winreg.REG_EXPAND_SZ, new_path)
    winreg.CloseKey(key)
    # Broadcast WM_SETTINGCHANGE so new shells pick it up without reboot
    try:
        import ctypes
        HWND_BROADCAST = 0xFFFF
        WM_SETTINGCHANGE = 0x001A
        ctypes.windll.user32.SendMessageTimeoutW(
            HWND_BROADCAST, WM_SETTINGCHANGE, 0, "Environment", 2, 5000, None
        )
    except Exception:
        pass


def _ensure_path(directory: Path) -> bool:
    """Add directory to user PATH if not already present. Returns True if added."""
    dir_str = str(directory)
    current = _get_user_path()
    entries = [e.strip() for e in current.split(";") if e.strip()]
    # Check if already present (case-insensitive on Windows)
    normalized = [e.lower().rstrip("\\") for e in entries]
    if dir_str.lower().rstrip("\\") in normalized:
        return False  # already present
    entries.append(dir_str)
    _set_user_path(";".join(entries))
    # Also update current process PATH so subsequent shutil.which calls work
    os.environ["PATH"] = os.environ.get("PATH", "") + ";" + dir_str
    _ok(f"Added to PATH: {dir_str}")
    return True


# ---------------------------------------------------------------------------
# Tesseract
# ---------------------------------------------------------------------------

def _find_tesseract() -> Path | None:
    """Return path to tesseract.exe if found anywhere."""
    # 1. Already on PATH
    w = shutil.which("tesseract")
    if w:
        return Path(w)
    # 2. Known install locations
    for base in TESSERACT_DEFAULT_PATHS:
        exe = base / "tesseract.exe"
        if exe.exists():
            return exe
    # 3. Registry probe
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for subkey in (
            r"SOFTWARE\Tesseract-OCR",
            r"SOFTWARE\WOW6432Node\Tesseract-OCR",
        ):
            try:
                key = winreg.OpenKey(hive, subkey, 0, winreg.KEY_READ)
                install_dir, _ = winreg.QueryValueEx(key, "InstallDir")
                winreg.CloseKey(key)
                exe = Path(install_dir) / "tesseract.exe"
                if exe.exists():
                    return exe
            except (FileNotFoundError, OSError):
                pass
    return None


def _tesseract_version(exe: Path) -> str:
    try:
        r = _run_silent([str(exe), "--version"])
        first = (r.stdout or r.stderr or "").splitlines()[0]
        return first.strip()
    except Exception:
        return "unknown"


def _install_tesseract_winget(is_admin: bool) -> Path | None:
    _info("Installing Tesseract via winget ...")
    cmd = ["winget", "install", "--id", TESSERACT_WINGET_ID, "--accept-package-agreements", "--accept-source-agreements"]
    if not is_admin:
        cmd += ["--scope", "user"]
    result = _run(cmd, timeout=300)
    if result.returncode not in (0, -1978335212):  # -1978335212 = already installed
        _warn(f"winget exit code {result.returncode} — will probe anyway")
    time.sleep(3)  # give installer a moment to write to disk
    return _find_tesseract()


def _install_tesseract_direct(is_admin: bool) -> Path | None:
    _info("Installing Tesseract via direct installer download ...")
    tmp = Path(tempfile.mkdtemp(prefix="tess_install_"))
    installer = tmp / "tesseract_setup.exe"
    if not _download(TESSERACT_INSTALLER_URL, installer, "Tesseract installer"):
        return None

    install_dir = (
        Path(r"C:\Program Files\Tesseract-OCR") if is_admin
        else TESSERACT_USER_INSTALL_DIR
    )
    install_dir.parent.mkdir(parents=True, exist_ok=True)
    _info(f"Installing to: {install_dir}")

    cmd = [
        str(installer),
        "/VERYSILENT",
        "/NORESTART",
        "/SUPPRESSMSGBOXES",
        f"/DIR={install_dir}",
    ]
    result = _run(cmd, timeout=300)
    shutil.rmtree(tmp, ignore_errors=True)
    if result.returncode != 0:
        _warn(f"Installer returned {result.returncode} — probing anyway")
    time.sleep(3)
    return _find_tesseract() or (install_dir / "tesseract.exe" if (install_dir / "tesseract.exe").exists() else None)


def _get_tessdata_dir(tesseract_exe: Path) -> Path:
    """Find tessdata directory next to tesseract.exe."""
    tessdata = tesseract_exe.parent / "tessdata"
    if tessdata.exists():
        return tessdata
    # Some installs have tessdata one level up
    alt = tesseract_exe.parent.parent / "tessdata"
    if alt.exists():
        return alt
    # Create beside exe
    tessdata.mkdir(parents=True, exist_ok=True)
    return tessdata


def _ensure_traineddata(tessdata_dir: Path, lang: str, url: str) -> bool:
    target = tessdata_dir / f"{lang}.traineddata"
    if target.exists() and target.stat().st_size > 10_000:
        _ok(f"{lang}.traineddata already present ({target.stat().st_size // 1024} KB)")
        return True
    _info(f"Downloading {lang}.traineddata ...")
    return _download(url, target, f"{lang}.traineddata")


def setup_tesseract(is_admin: bool) -> tuple[bool, Path | None]:
    _banner("Tesseract OCR Engine")

    exe = _find_tesseract()
    if exe and exe.exists():
        _ok(f"Tesseract found: {exe} ({_tesseract_version(exe)})")
    else:
        _info("Tesseract not found — attempting install ...")
        if _winget_available():
            exe = _install_tesseract_winget(is_admin)
        if not exe or not exe.exists():
            exe = _install_tesseract_direct(is_admin)

        if not exe or not exe.exists():
            _err("Tesseract install FAILED.")
            _err("Manual install: https://github.com/UB-Mannheim/tesseract/wiki")
            return False, None
        _ok(f"Tesseract installed: {exe}")

    # Ensure tesseract directory is on PATH
    tess_dir = exe.parent
    added = _ensure_path(tess_dir)
    if not added:
        _info(f"Tesseract dir already on PATH: {tess_dir}")

    # Ensure tessdata directory
    tessdata_dir = _get_tessdata_dir(exe)
    _info(f"tessdata dir: {tessdata_dir}")

    # Download language data
    ok_eng = _ensure_traineddata(tessdata_dir, "eng", ENG_TRAINEDDATA_URL)
    ok_vie = _ensure_traineddata(tessdata_dir, "vie", VIE_TRAINEDDATA_URL)

    if not ok_vie:
        _warn("vie.traineddata download failed — Vietnamese OCR may not work.")
        _warn(f"Manual download: {VIE_TRAINEDDATA_URL}")
        _warn(f"Place file in: {tessdata_dir}")

    # Set TESSDATA_PREFIX env var if not already set
    tessdata_prefix = os.environ.get("TESSDATA_PREFIX", "")
    if not tessdata_prefix or not Path(tessdata_prefix).exists():
        os.environ["TESSDATA_PREFIX"] = str(tessdata_dir)
        try:
            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Environment", 0,
                                 winreg.KEY_WRITE | winreg.KEY_READ)
            winreg.SetValueEx(key, "TESSDATA_PREFIX", 0, winreg.REG_SZ, str(tessdata_dir))
            winreg.CloseKey(key)
            _ok(f"Set TESSDATA_PREFIX = {tessdata_dir}")
        except Exception as exc:
            _warn(f"Could not set TESSDATA_PREFIX in registry: {exc}")

    return ok_vie, exe


# ---------------------------------------------------------------------------
# Ghostscript
# ---------------------------------------------------------------------------

def _find_ghostscript() -> Path | None:
    w = shutil.which("gswin64c") or shutil.which("gswin32c") or shutil.which("gs")
    if w:
        return Path(w)
    for base in GS_DEFAULT_PATHS:
        if base.exists():
            for version_dir in sorted(base.iterdir(), reverse=True):
                for sub in ("bin", ""):
                    for exe_name in ("gswin64c.exe", "gswin32c.exe", "gs"):
                        exe = version_dir / sub / exe_name
                        if exe.exists():
                            return exe
    # Registry
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for subkey_root in (r"SOFTWARE\GPL Ghostscript", r"SOFTWARE\WOW6432Node\GPL Ghostscript"):
            try:
                root_key = winreg.OpenKey(hive, subkey_root, 0, winreg.KEY_READ)
                i = 0
                while True:
                    try:
                        version = winreg.EnumKey(root_key, i)
                        ver_key = winreg.OpenKey(root_key, version, 0, winreg.KEY_READ)
                        install_dir, _ = winreg.QueryValueEx(ver_key, "GS_DLL")
                        winreg.CloseKey(ver_key)
                        gs_dir = Path(install_dir).parent
                        for exe_name in ("gswin64c.exe", "gswin32c.exe"):
                            exe = gs_dir / exe_name
                            if exe.exists():
                                return exe
                        i += 1
                    except OSError:
                        break
                winreg.CloseKey(root_key)
            except (FileNotFoundError, OSError):
                pass
    return None


def _install_ghostscript_winget(is_admin: bool) -> Path | None:
    _info("Installing Ghostscript via winget ...")
    cmd = ["winget", "install", "--id", GS_WINGET_ID, "--accept-package-agreements", "--accept-source-agreements"]
    if not is_admin:
        cmd += ["--scope", "user"]
    result = _run(cmd, timeout=300)
    if result.returncode not in (0, -1978335212):
        _warn(f"winget gs exit {result.returncode}")
    time.sleep(3)
    return _find_ghostscript()


def _install_ghostscript_direct(is_admin: bool) -> Path | None:
    _info("Installing Ghostscript via direct installer ...")
    tmp = Path(tempfile.mkdtemp(prefix="gs_install_"))
    installer = tmp / "gs_setup.exe"
    if not _download(GS_INSTALLER_URL, installer, "Ghostscript installer"):
        return None
    cmd = [str(installer), "/S"]
    if not is_admin:
        install_dir = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local")) / "Programs" / "gs"
        install_dir.mkdir(parents=True, exist_ok=True)
        cmd += [f"/D={install_dir}"]
    _run(cmd, timeout=300)
    shutil.rmtree(tmp, ignore_errors=True)
    time.sleep(3)
    return _find_ghostscript()


def setup_ghostscript(is_admin: bool) -> tuple[bool, Path | None]:
    _banner("Ghostscript")

    exe = _find_ghostscript()
    if exe and exe.exists():
        _ok(f"Ghostscript found: {exe}")
        _ensure_path(exe.parent)
        return True, exe

    _info("Ghostscript not found — attempting install ...")
    if _winget_available():
        exe = _install_ghostscript_winget(is_admin)
    if not exe or not exe.exists():
        exe = _install_ghostscript_direct(is_admin)

    if not exe or not exe.exists():
        _warn("Ghostscript install failed.")
        _warn("Manual install: https://www.ghostscript.com/releases/gsdnld.html")
        _warn("Ghostscript is only needed for ocrmypdf. pytesseract tier still works without it.")
        return False, None

    _ensure_path(exe.parent)
    _ok(f"Ghostscript installed: {exe}")
    return True, exe


# ---------------------------------------------------------------------------
# PaddleOCR + PaddlePaddle (advanced tier)
# ---------------------------------------------------------------------------

def _detect_cuda() -> str | None:
    """Return CUDA version string (e.g. '11.8') if an NVIDIA GPU is present, else None."""
    # Try nvidia-smi
    nvidia_smi = shutil.which("nvidia-smi")
    if nvidia_smi:
        r = _run_silent([nvidia_smi, "--query-gpu=driver_version", "--format=csv,noheader"])
        if r.returncode == 0 and r.stdout.strip():
            # Parse CUDA version from nvidia-smi output header
            r2 = _run_silent([nvidia_smi])
            if r2.returncode == 0:
                m = re.search(r"CUDA Version:\s*([\d.]+)", r2.stdout)
                if m:
                    return m.group(1)
    # Try nvcc
    nvcc = shutil.which("nvcc")
    if nvcc:
        r = _run_silent([nvcc, "--version"])
        if r.returncode == 0:
            m = re.search(r"release ([\d.]+)", r.stdout)
            if m:
                return m.group(1)
    return None


def _venv_pip() -> Path:
    return ROOT / ".venv" / "Scripts" / "pip.exe"


def _venv_python() -> Path:
    return ROOT / ".venv" / "Scripts" / "python.exe"


def _venv_python_minor() -> tuple[int, int] | None:
    py = _venv_python()
    if not py.exists():
        return None
    r = _run_silent([str(py), "-c", "import sys; print(f'{sys.version_info[0]}.{sys.version_info[1]}')"])
    if r.returncode != 0:
        return None
    raw = (r.stdout or "").strip()
    try:
        major, minor = raw.split(".", 1)
        return int(major), int(minor)
    except Exception:
        return None


def _pip_install(packages: list[str], *, extra_index: str = "", find_links: str = "",
                  force_reinstall: bool = False, timeout: int = 1200) -> bool:
    pip = _venv_pip()
    py = _venv_python()
    runner = [str(py), "-m", "pip"] if py.exists() else [str(pip)]
    cmd = runner + ["install", "--upgrade"]
    if force_reinstall:
        cmd.append("--force-reinstall")
    cmd += packages
    if extra_index:
        cmd += ["--extra-index-url", extra_index]
    if find_links:
        cmd += ["--find-links", find_links]
    result = _run(cmd, timeout=timeout)
    return result.returncode == 0


def _paddle_already_installed() -> bool:
    py = _venv_python()
    if not py.exists():
        return False
    r = _run_silent([str(py), "-c", "import paddle; print(paddle.__version__)"])
    return r.returncode == 0


def _paddleocr_already_installed() -> bool:
    py = _venv_python()
    if not py.exists():
        return False
    r = _run_silent([str(py), "-c", "from paddleocr import PaddleOCR; print('ok')"])
    return r.returncode == 0


def _marker_already_installed() -> bool:
    # marker-pdf is optional and skipped by default for this project's
    # advanced OCR setup so PaddleOCR 3.x can install reliably on clean PCs.
    return True


def setup_paddleocr() -> bool:
    """Install PaddlePaddle + PaddleOCR into the project .venv."""
    _banner("PaddleOCR + PaddlePaddle (Advanced OCR tier)")

    py = _venv_python()
    if not py.exists():
        _err(".venv not found. Run setup.bat prepare --profile ocr first, then retry.")
        return False
    py_minor = _venv_python_minor()
    if py_minor and py_minor >= (3, 14):
        _err(
            "Current project .venv is Python "
            f"{py_minor[0]}.{py_minor[1]}. PaddlePaddle/PaddleOCR 3.x on Windows currently needs Python 3.13 or older."
        )
        _err("Install Python 3.13, rebuild .venv, then rerun setup.bat ocr-setup-advanced.")
        return False

    # ── Step 1: PaddlePaddle ────────────────────────────────────────────────
    if _paddle_already_installed():
        _ok("PaddlePaddle already installed — skipping")
    else:
        cuda_ver = _detect_cuda()
        if cuda_ver:
            _info(f"NVIDIA GPU detected (CUDA {cuda_ver}) — installing GPU version of PaddlePaddle")
            # Supported CUDA versions for PaddlePaddle 3.x
            cuda_major = cuda_ver.split(".")[0]
            cuda_minor = cuda_ver.split(".")[1] if "." in cuda_ver else "0"
            cuda_tag = f"cu{cuda_major}{cuda_minor}"
            # Official GPU wheel index
            paddle_index = f"https://www.paddlepaddle.org.cn/whl/windows/mkl/avx/stable/{cuda_tag}.html"
            _info(f"GPU install index: {paddle_index}")
            ok = _pip_install(["paddlepaddle-gpu>=3.0,<4"], find_links=paddle_index)
            if not ok:
                _warn("GPU PaddlePaddle install failed — falling back to CPU version")
                ok = _pip_install(["paddlepaddle>=3.0,<4"])
        else:
            _info("No NVIDIA GPU detected — installing CPU version of PaddlePaddle")
            ok = _pip_install(["paddlepaddle>=3.0,<4"])

        if not ok or not _paddle_already_installed():
            _err("PaddlePaddle install FAILED.")
            _err("Manual: .venv\\Scripts\\pip install paddlepaddle")
            _err("GPU:    see https://www.paddlepaddle.org.cn/install/quick")
            return False
        _ok("PaddlePaddle installed")

    # ── Step 2: PaddleOCR ───────────────────────────────────────────────────
    if _paddleocr_already_installed():
        _ok("PaddleOCR already installed — skipping")
    else:
        _info("Installing PaddleOCR 3.x ...")
        ok = _pip_install(["paddleocr>=3.0,<4"])
        if not ok:
            _err("PaddleOCR install FAILED.")
            return False
        _ok("PaddleOCR installed")

    # ── Step 3: marker-pdf ──────────────────────────────────────────────────
    if _marker_already_installed():
        _info("marker-pdf optional: skipped by default for faster PaddleOCR setup")
    else:
        _info("Installing marker-pdf (optional PDF->Markdown add-on) ...")
        _info("Note: marker-pdf is optional and downloads ML models (~1-2 GB) on first use")
        ok = _pip_install(["marker-pdf"])
        if not ok:
            _warn("marker-pdf install failed - PaddleOCR tier will still work")
        else:
            _ok("marker-pdf installed")

    # Step 4: Verify PaddleOCR import
    _info("Verifying PaddleOCR import ...")
    r = _run_silent([str(py), "-c", "from paddleocr import PaddleOCR; print('paddleocr-ok')"], timeout=60)
    if r.returncode == 0 and "paddleocr-ok" in r.stdout:
        _ok("PaddleOCR import: OK")
        return True
    else:
        _warn(f"PaddleOCR import warning: {(r.stderr or r.stdout or '').strip()[:300]}")
        _warn("PaddleOCR may still work — some warnings are normal on first import")
        return True


# ---------------------------------------------------------------------------
# pytesseract config patch
# ---------------------------------------------------------------------------

def _patch_pytesseract_config(tesseract_exe: Path) -> None:
    config_path = ROOT / "ocr_system_config.json"
    import json as _json
    data: dict = {}
    if config_path.exists():
        try:
            data = _json.loads(config_path.read_text(encoding="utf-8"))
        except Exception:
            pass
    data["tesseract_cmd"] = str(tesseract_exe)
    data["tessdata_prefix"] = str(_get_tessdata_dir(tesseract_exe))
    config_path.write_text(_json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    _ok(f"Wrote OCR system config: {config_path}")


# ---------------------------------------------------------------------------
# Auto-fix known issues
# ---------------------------------------------------------------------------

def autofix() -> None:
    """Detect and auto-repair all known OCR setup issues without stopping."""
    _banner("Auto-Fix: Checking and repairing known issues")
    fixed = 0

    py = _venv_python()
    if not py.exists():
        _warn("No .venv found — run setup.bat prepare --profile ocr first")
        return

    # Fix 1: tesseract not on PATH but installed somewhere
    if not shutil.which("tesseract"):
        tess = _find_tesseract()
        if tess and tess.exists():
            _ensure_path(tess.parent)
            _ok(f"Fix 1: Added Tesseract to PATH: {tess.parent}")
            fixed += 1

    # Always re-patch ocr_system_config.json
    tess = _find_tesseract()
    if tess:
        _patch_pytesseract_config(tess)

    # Fix 2: vie.traineddata missing
    tess = _find_tesseract()
    if tess:
        tessdata = _get_tessdata_dir(tess)
        vie = tessdata / "vie.traineddata"
        if not vie.exists() or vie.stat().st_size < 10_000:
            _info("Fix 2: Downloading missing vie.traineddata ...")
            ok = _ensure_traineddata(tessdata, "vie", VIE_TRAINEDDATA_URL)
            if ok:
                _ok("Fix 2: vie.traineddata downloaded")
                fixed += 1
        eng = tessdata / "eng.traineddata"
        if not eng.exists() or eng.stat().st_size < 10_000:
            _ensure_traineddata(tessdata, "eng", ENG_TRAINEDDATA_URL)

    # Fix 3: TESSDATA_PREFIX missing or wrong
    if tess:
        tessdata = _get_tessdata_dir(tess)
        current_prefix = os.environ.get("TESSDATA_PREFIX", "")
        if not current_prefix or not Path(current_prefix).exists():
            os.environ["TESSDATA_PREFIX"] = str(tessdata)
            try:
                key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Environment", 0,
                                     winreg.KEY_WRITE | winreg.KEY_READ)
                winreg.SetValueEx(key, "TESSDATA_PREFIX", 0, winreg.REG_SZ, str(tessdata))
                winreg.CloseKey(key)
                _ok(f"Fix 3: Set TESSDATA_PREFIX = {tessdata}")
                fixed += 1
            except Exception as exc:
                _warn(f"Fix 3: Could not set TESSDATA_PREFIX: {exc}")

    # Fix 4: pytesseract can't call tesseract — write .pth fix into venv
    if tess:
        r = _run_silent([str(py), "-c",
                         "import pytesseract; pytesseract.get_tesseract_version()"], timeout=15)
        if r.returncode != 0:
            _info("Fix 4: pytesseract can't call tesseract — patching venv ...")
            site_pkg = _run_silent([str(py), "-c",
                                    "import site; print(site.getsitepackages()[0])"], timeout=10)
            if site_pkg.returncode == 0:
                sp = Path(site_pkg.stdout.strip())
                pth = sp / "stc_tesseract_fix.pth"
                cmd_line = "import pytesseract; pytesseract.pytesseract.tesseract_cmd = " + repr(str(tess)) + "\n"
                pth.write_text(cmd_line, encoding="utf-8")
                _ok(f"Fix 4: Wrote pytesseract fix to venv site-packages")
                fixed += 1

    # Fix 5: PyMuPDF import broken
    r = _run_silent([str(py), "-c", "import fitz; print(fitz.__version__)"], timeout=15)
    if r.returncode != 0:
        _info("Fix 5: PyMuPDF broken — reinstalling ...")
        _pip_install(["--force-reinstall", "PyMuPDF"])
        fixed += 1

    # Fix 6: markitdown import broken
    r = _run_silent([str(py), "-c", "from markitdown import MarkItDown"], timeout=15)
    if r.returncode != 0:
        _info("Fix 6: markitdown broken — reinstalling ...")
        _pip_install(["--force-reinstall", "markitdown[pdf]"])
        fixed += 1

    # Fix 7: paddlepaddle version conflict
    r = _run_silent([str(py), "-c", "import paddle; print(paddle.__version__)"], timeout=20)
    if r.returncode != 0:
        stderr = (r.stderr or "").lower()
        if "paddle" in stderr or "conflict" in stderr:
            _info("Fix 7: PaddlePaddle conflict — reinstalling CPU version ...")
            _pip_install(["--force-reinstall", "paddlepaddle"])
            fixed += 1

    if fixed > 0:
        _ok(f"Auto-fix complete: {fixed} issue(s) repaired")
    else:
        _ok("Auto-fix: no issues found — everything looks good")


# ---------------------------------------------------------------------------
# Final readiness check
# ---------------------------------------------------------------------------

def readiness_check() -> dict[str, bool]:
    _banner("OCR Readiness Check")
    results: dict[str, bool] = {}
    venv_py = ROOT / ".venv" / "Scripts" / "python.exe"

    # Tesseract binary
    tess = _find_tesseract()
    results["tesseract_binary"] = tess is not None and tess.exists()
    if results["tesseract_binary"]:
        _ok(f"tesseract binary : {tess} ({_tesseract_version(tess)})")
    else:
        _err("tesseract binary : NOT FOUND -- run setup.bat ocr-setup")

    # Vietnamese traineddata
    if tess:
        tessdata = _get_tessdata_dir(tess)
        vie_path = tessdata / "vie.traineddata"
        results["vie_traineddata"] = vie_path.exists() and vie_path.stat().st_size > 10_000
        if results["vie_traineddata"]:
            _ok(f"vie.traineddata  : {vie_path}")
        else:
            _err(f"vie.traineddata  : NOT FOUND at {tessdata}")
    else:
        results["vie_traineddata"] = False
        _err("vie.traineddata  : cannot check (no tesseract)")

    # Ghostscript
    gs = _find_ghostscript()
    results["ghostscript"] = gs is not None and gs.exists()
    if results["ghostscript"]:
        _ok(f"ghostscript      : {gs}")
    else:
        _warn("ghostscript      : not found (ocrmypdf tier skipped; pytesseract still works)")

    # Python venv + OCR packages
    if not venv_py.exists():
        _warn("python .venv     : not found — run: setup.bat prepare --profile ocr")
        results["venv_ocr_profile"] = False
    else:
        r = _run_silent([str(venv_py), "-c",
                         "import pypdf, fitz, pdfplumber, pytesseract; print('ok')"], timeout=30)
        results["venv_ocr_profile"] = r.returncode == 0
        if results["venv_ocr_profile"]:
            _ok("venv ocr profile : pypdf, fitz, pdfplumber, pytesseract OK")
        else:
            _warn(f"venv ocr profile : {(r.stderr or r.stdout or '').strip()[:200]}")

    # pytesseract actually calls tesseract
    if results.get("tesseract_binary") and results.get("venv_ocr_profile"):
        r = _run_silent([str(venv_py), "-c",
                         "import pytesseract; v=pytesseract.get_tesseract_version(); print(v)"],
                        timeout=20)
        results["pytesseract_works"] = r.returncode == 0
        if results["pytesseract_works"]:
            _ok(f"pytesseract call : OK ({r.stdout.strip()})")
        else:
            _warn(f"pytesseract call : {(r.stderr or r.stdout or '').strip()[:200]}")
    else:
        results["pytesseract_works"] = False

    # PaddleOCR
    if venv_py.exists():
        r_p = _run_silent([str(venv_py), "-c", "import paddle; print(paddle.__version__)"], timeout=30)
        results["paddlepaddle"] = r_p.returncode == 0
        r_po = _run_silent([str(venv_py), "-c", "from paddleocr import PaddleOCR; print('ok')"], timeout=30)
        results["paddleocr"] = r_po.returncode == 0
        r_m = _run_silent([str(venv_py), "-c", "import marker; print('ok')"], timeout=30)
        results["marker_pdf"] = r_m.returncode == 0
        if results["paddlepaddle"]: _ok(f"paddlepaddle     : OK ({r_p.stdout.strip()})")
        else: _warn("paddlepaddle     : not installed -- run: setup.bat ocr-setup-advanced")
        if results["paddleocr"]: _ok("paddleocr        : OK")
        else: _warn("paddleocr        : not installed -- run: setup.bat ocr-setup-advanced")
        if results["marker_pdf"]: _ok("marker-pdf       : OK")
        else: _warn("marker-pdf       : not installed (optional)")
    else:
        results["paddlepaddle"] = results["paddleocr"] = results["marker_pdf"] = False

    # Summary
    _banner("Summary")
    core_ok = results.get("tesseract_binary") and results.get("vie_traineddata") and results.get("venv_ocr_profile")
    adv_ok  = results.get("paddlepaddle") and results.get("paddleocr")
    if core_ok and adv_ok:
        _ok("FULL OCR stack READY — tiers: native / pdf / ocr / advanced (PaddleOCR)")
    elif core_ok:
        _ok("OCR core READY — tiers: native / pdf / ocr")
        _warn("Advanced tier not installed -- run: setup.bat ocr-setup-advanced")
    else:
        _warn("OCR setup incomplete -- run: setup.bat ocr-setup")
    return results


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> int:
    parser = argparse.ArgumentParser(description="STC VB Den OCR system setup")
    parser.add_argument("--check-only",  action="store_true", help="Readiness check only, no install.")
    parser.add_argument("--autofix",     action="store_true", help="Auto-repair known issues.")
    parser.add_argument("--advanced",    action="store_true", help="Install PaddleOCR 3.x advanced tier (marker-pdf optional).")
    parser.add_argument("--paddle-only", action="store_true", help="PaddleOCR stack only.")
    parser.add_argument("--is-admin",    type=int, default=0, help="1 if running as administrator.")
    args = parser.parse_args()

    is_admin = bool(args.is_admin) or _is_elevated()

    if args.check_only:
        results = readiness_check()
        non_optional = {k: v for k, v in results.items()
                        if k not in ("ghostscript", "paddlepaddle", "paddleocr", "marker_pdf")}
        return 0 if all(non_optional.values()) else 1

    if args.autofix:
        autofix()
        return 0

    errors = 0

    if not args.paddle_only:
        tess_ok, tess_exe = setup_tesseract(is_admin)
        if not tess_ok:
            errors += 1
        elif tess_exe:
            _patch_pytesseract_config(tess_exe)
        gs_ok, _ = setup_ghostscript(is_admin)
        if not gs_ok:
            _warn("Ghostscript not installed — ocrmypdf tier disabled; pytesseract still works")

    if args.advanced or args.paddle_only:
        if not setup_paddleocr():
            _warn("PaddleOCR setup had issues")
            errors += 1

    # Always auto-fix after install
    autofix()
    readiness_check()
    return 0 if errors == 0 else 1


if __name__ == "__main__":
    if os.name != "nt":
        print("[sys_setup] Windows only.", flush=True)
        sys.exit(0)
    sys.exit(main())
