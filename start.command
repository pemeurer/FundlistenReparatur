#!/bin/bash
# Fundlisten-Reparatur starten (macOS / Linux) – im Finder doppelklicken.
# Alternativ ohne Python: die fertige App von GitHub (Releases) verwenden.
cd "$(dirname "$0")" || exit 1
if ! command -v python3 >/dev/null 2>&1; then
  echo "Python 3 wurde nicht gefunden. Bitte von https://www.python.org/downloads/ installieren."
  read -r -p "Eingabetaste zum Schließen …"
  exit 1
fi
python3 -c "import openpyxl" 2>/dev/null || python3 -m pip install --user openpyxl
exec python3 "Fundlisten-Reparatur.pyw" "$@"
