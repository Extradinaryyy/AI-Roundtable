#!/usr/bin/env bash
set -euo pipefail
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"
export PYTHONUTF8=1

if ! command -v python3 >/dev/null 2>&1; then
  echo "[ERROR] python3 (3.10+) not found." >&2
  exit 1
fi

python3 "$SCRIPT_DIR/web_ui.py" "$@"
