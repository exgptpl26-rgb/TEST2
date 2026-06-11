# -*- coding: utf-8 -*-
"""Dependency verifier/repair helper for the STC VB Den portable task.

The script is intentionally conservative:
- It first reuses any Python runtime that already imports the required modules.
- It only installs packages when --repair is passed and no working runtime exists.
- Installs use --only-binary=:all: to avoid long source builds on clean machines.
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path


ROOT = Path(__file__).absolute().parent
DEPS_DIR = ROOT / ".deps"
VENV_PY = ROOT / ".venv" / "Scripts" / "python.exe"
REQ_FILE = ROOT / "requirements.txt"
REQ_FILES = {
    "core": ROOT / "requirements.txt",
    "pdf": ROOT / "requirements-pdf.txt",
    "ocr": ROOT / "requirements-ocr.txt",
    "advanced": ROOT / "requirements-ocr-advanced.txt",
}
REPORT_FILE = ROOT / "dependency_doctor_report.json"
BROWSERS_DIR = ROOT / ".ms-playwright"
PROFILE_IMPORT_SPECS = {
    "core": ["pandas", "openpyxl", "playwright"],
    "pdf": ["pandas", "openpyxl", "playwright", "pypdf", "docx", "cryptography", "fitz", "pdfplumber", "pymupdf4llm", "markitdown"],
    "ocr": ["pandas", "openpyxl", "playwright", "pypdf", "docx", "cryptography", "fitz", "pdfplumber", "pymupdf4llm", "markitdown", "pytesseract", "ocrmypdf", "docling"],
    "advanced": ["pandas", "openpyxl", "playwright", "pypdf", "docx", "cryptography", "fitz", "pdfplumber", "pymupdf4llm", "markitdown", "pytesseract", "ocrmypdf", "docling", "paddleocr", "marker"],
}


def _run(cmd: list[str], timeout: int = 60, env: dict[str, str] | None = None) -> dict:
    started = time.time()
    try:
        proc = subprocess.run(
            cmd,
            cwd=str(ROOT),
            text=True,
            capture_output=True,
            timeout=timeout,
            env=env,
            check=False,
        )
        return {
            "cmd": cmd,
            "returncode": proc.returncode,
            "stdout": proc.stdout.strip(),
            "stderr": proc.stderr.strip()[-4000:],
            "seconds": round(time.time() - started, 2),
        }
    except Exception as exc:
        return {
            "cmd": cmd,
            "returncode": 999,
            "stdout": "",
            "stderr": repr(exc),
            "seconds": round(time.time() - started, 2),
        }


def _env_with_deps() -> dict[str, str]:
    env = os.environ.copy()
    current = env.get("PYTHONPATH", "")
    env["PYTHONPATH"] = str(DEPS_DIR) + (os.pathsep + current if current else "")
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    env["PIP_DISABLE_PIP_VERSION_CHECK"] = "1"
    env["PIP_NO_PYTHON_VERSION_WARNING"] = "1"
    BROWSERS_DIR.mkdir(exist_ok=True)
    env["PLAYWRIGHT_BROWSERS_PATH"] = str(BROWSERS_DIR)
    return env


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


def _import_probe_code(profile: str) -> str:
    modules = PROFILE_IMPORT_SPECS[_normalize_dep_profile(profile)]
    return (
        "import importlib.util, json, sys; "
        f"required={modules!r}; "
        "missing=[name for name in required if importlib.util.find_spec(name) is None]; "
        "assert not missing, json.dumps(missing); "
        "print(sys.executable)"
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


def _candidate_commands() -> list[tuple[str, list[str]]]:
    candidates: list[tuple[str, list[str]]] = []
    env_python = os.environ.get("STC_PYTHON")
    if env_python:
        candidates.append(("STC_PYTHON", [env_python]))
    if VENV_PY.exists():
        candidates.append((".venv", [str(VENV_PY)]))
    for path in _extra_python_probe_paths():
        candidates.append((str(path), [str(path)]))
    if shutil.which("py"):
        candidates.extend(
            [
                ("py -3.11", ["py", "-3.11"]),
                ("py -3.12", ["py", "-3.12"]),
                ("py -3.13", ["py", "-3.13"]),
                ("py -3.14", ["py", "-3.14"]),
                ("py -3", ["py", "-3"]),
                ("py -3.14t", ["py", "-3.14t"]),
            ]
        )
    if shutil.which("python"):
        candidates.append(("python", ["python"]))

    unique: list[tuple[str, list[str]]] = []
    seen: set[str] = set()
    for label, cmd in candidates:
        key = "\0".join(cmd)
        if key not in seen:
            unique.append((label, cmd))
            seen.add(key)
    return unique


def _verify(label: str, cmd: list[str], profile: str) -> dict:
    result = _run(cmd + ["-c", _import_probe_code(profile)], timeout=45, env=_env_with_deps())
    return {
        "label": label,
        "cmd": cmd,
        "ok": result["returncode"] == 0,
        "executable": result["stdout"].splitlines()[-1] if result["stdout"] else "",
        "result": result,
    }


def _first_runnable() -> tuple[str, list[str]] | None:
    for label, cmd in _candidate_commands():
        result = _run(cmd + ["-c", "import sys; print(sys.executable)"], timeout=20)
        if result["returncode"] == 0:
            return label, cmd
    return None


def _install_deps(cmd: list[str], wheelhouse: Path | None = None, profile: str = "core") -> dict:
    DEPS_DIR.mkdir(exist_ok=True)
    install_cmd = cmd + [
        "-m",
        "pip",
        "install",
        "--upgrade",
        "--only-binary=:all:",
        "--target",
        str(DEPS_DIR),
        "--no-warn-script-location",
    ]
    if wheelhouse and wheelhouse.exists() and any(wheelhouse.glob("*.whl")):
        install_cmd.extend(["--no-index", "--find-links", str(wheelhouse)])
    install_cmd.extend(_requirements_args(profile))
    return _run(install_cmd, timeout=600, env=_env_with_deps())


def _ensure_playwright(cmd: list[str]) -> dict:
    return _run(cmd + ["-m", "playwright", "install", "chromium"], timeout=600, env=_env_with_deps())


def main() -> int:
    parser = argparse.ArgumentParser(description="Verify or repair STC task dependencies.")
    parser.add_argument("--repair", action="store_true", help="Install missing dependencies if needed.")
    parser.add_argument("--ensure-browser", action="store_true", help="Run Playwright Chromium install.")
    parser.add_argument("--wheelhouse", default=str(ROOT / "wheelhouse"), help="Optional offline wheelhouse.")
    parser.add_argument(
        "--profile",
        default=os.environ.get("STC_DEP_PROFILE", "core"),
        choices=sorted(REQ_FILES.keys()),
        help="Dependency profile to verify/install: core, pdf, ocr, advanced.",
    )
    args = parser.parse_args()
    profile = _normalize_dep_profile(args.profile)

    report: dict = {
        "root": str(ROOT),
        "profile": profile,
        "requirements_file": str(_requirements_file(profile)),
        "repair": bool(args.repair),
        "ensure_browser": bool(args.ensure_browser),
        "candidates": [],
        "actions": [],
        "ok": False,
        "selected": None,
    }

    for label, cmd in _candidate_commands():
        check = _verify(label, cmd, profile)
        report["candidates"].append(check)
        if check["ok"]:
            report["ok"] = True
            report["selected"] = {"label": label, "cmd": cmd, "executable": check["executable"], "profile": profile}
            if args.ensure_browser:
                browser_result = _ensure_playwright(cmd)
                report["actions"].append({"action": "playwright_install_chromium", "result": browser_result})
                report["ok"] = browser_result["returncode"] == 0
            REPORT_FILE.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
            print(json.dumps(report["selected"], ensure_ascii=False))
            return 0 if report["ok"] else 1

    if args.repair:
        runnable = _first_runnable()
        if runnable:
            label, cmd = runnable
            install_result = _install_deps(cmd, wheelhouse=Path(args.wheelhouse), profile=profile)
            report["actions"].append({"action": "install_deps", "label": label, "result": install_result})
            check = _verify(label, cmd, profile)
            report["candidates"].append(check)
            if check["ok"]:
                report["ok"] = True
                report["selected"] = {"label": label, "cmd": cmd, "executable": check["executable"], "profile": profile}
                if args.ensure_browser:
                    browser_result = _ensure_playwright(cmd)
                    report["actions"].append({"action": "playwright_install_chromium", "result": browser_result})
                    report["ok"] = browser_result["returncode"] == 0

    REPORT_FILE.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    if report["ok"]:
        print(json.dumps(report["selected"], ensure_ascii=False))
        return 0
    print("Dependency verification failed. See dependency_doctor_report.json.", file=sys.stderr)
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
