#!/bin/zsh

set -e

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"

pkill -f "scripts/excel_to_csv_native.py" >/dev/null 2>&1 || true
sleep 0.2

if [ -x ".venv/bin/python" ]; then
  ".venv/bin/python" "scripts/excel_to_csv_native.py"
else
  python3 "scripts/excel_to_csv_native.py"
fi
