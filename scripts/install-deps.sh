#!/usr/bin/env bash
set -euo pipefail
PLUGIN_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
if python3 -m venv "$PLUGIN_DIR/.venv" 2>/dev/null; then
  "$PLUGIN_DIR/.venv/bin/python" -m pip install --upgrade pip
  "$PLUGIN_DIR/.venv/bin/python" -m pip install --upgrade -r "$PLUGIN_DIR/requirements.txt"
else
  echo "python3-venv/ensurepip unavailable; installing dependencies into plugin vendor/ directory" >&2
  python3 -m pip install --target "$PLUGIN_DIR/vendor" --upgrade -r "$PLUGIN_DIR/requirements.txt"
fi
