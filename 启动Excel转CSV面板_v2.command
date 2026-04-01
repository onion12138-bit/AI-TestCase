#!/bin/zsh

set -e

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"

# v2 默认仍启动 GUI 版；原生版仅作为备用，不替代原有界面。
pkill -f "scripts/excel_to_csv_gui.py" >/dev/null 2>&1 || true
pkill -f "scripts/excel_to_csv_web.py" >/dev/null 2>&1 || true
pkill -f "scripts/excel_to_csv_native.py" >/dev/null 2>&1 || true
sleep 0.2

if [ -x ".venv/bin/python" ]; then
  ".venv/bin/python" "scripts/excel_to_csv_gui.py"
else
  python3 "scripts/excel_to_csv_gui.py"
fi
