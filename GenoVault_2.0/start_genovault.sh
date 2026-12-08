#!/usr/bin/env bash
cd "$(dirname "$0")" || exit 1
PY=python3; command -v python3 >/dev/null || PY=python
if ! "$PY" -c "import openpyxl, cryptography" 2>/dev/null; then
  echo "First run: installing required packages (openpyxl, cryptography) ..."
  "$PY" -m pip install --user -r requirements.txt || { echo "Install failed. Run: $PY -m pip install openpyxl cryptography"; exit 1; }
fi
"$PY" genovault.py "$@"
