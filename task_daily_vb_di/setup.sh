#!/usr/bin/env bash
set -euo pipefail
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"
export PYTHONUTF8=1
export PYTHONIOENCODING=utf-8
PY=""
for cmd in "python3.11" "python3.12" "python3" "python"; do
  if command -v "$cmd" &>/dev/null; then PY="$cmd"; break; fi
done
if [ -z "$PY" ]; then echo "[setup] Python 3 not found."; exit 1; fi
exec "$PY" "$SCRIPT_DIR/portable_setup.py" "$@"
