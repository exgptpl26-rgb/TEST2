#!/usr/bin/env sh
set -eu

ROOT_DIR=$(CDPATH= cd -- "$(dirname -- "$0")" && pwd)
cd "$ROOT_DIR"

export PYTHONUTF8=1
export PYTHONIOENCODING=utf-8

if [ ! -f "$ROOT_DIR/portable_setup.py" ]; then
  echo "[setup] portable_setup.py not found." >&2
  exit 1
fi

if command -v python3 >/dev/null 2>&1; then
  PY_CMD=python3
elif command -v python >/dev/null 2>&1; then
  PY_CMD=python
else
  echo "[setup] Python 3 not found. Install Python 3.11+ and retry." >&2
  exit 1
fi

exec "$PY_CMD" "$ROOT_DIR/portable_setup.py" "$@"
