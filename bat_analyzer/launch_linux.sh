#!/usr/bin/env bash
set -euo pipefail
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR/.."

if [ ! -x ".venv/bin/python" ]; then
  echo "Setting up local Python environment for TX Bat Acoustic Analyzer..."
  python3 -m venv .venv
  .venv/bin/pip install --quiet openpyxl python-docx tzdata
fi

exec .venv/bin/python -m bat_analyzer gui
