#!/bin/bash
# Doppelklick: holt die Messwerte vom Pi und baut Stromverbrauch.xlsx neu.
cd "$(dirname "$0")"
python3 -c "import openpyxl" 2>/dev/null || { echo "openpyxl fehlt, installiere lokal ..."; python3 -m pip install --user openpyxl; }
python3 excel_bauen.py
echo
echo "Excel-Datei: $(cd .. && pwd)/Stromverbrauch.xlsx"
open "$(cd .. && pwd)/Stromverbrauch.xlsx" 2>/dev/null
read -n 1 -s -r -p "Taste drücken zum Schließen ..."
