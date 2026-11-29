#!/bin/bash
# Doppelklick: holt Strom- und Balkon-Daten vom Raspberry Pi und baut beide Excel-Dateien neu.
cd "$(dirname "$0")"
python3 -c "import openpyxl" 2>/dev/null || python3 -m pip install --user openpyxl
python3 pi_abfrage.py
read -n 1 -s -r -p "Taste drücken zum Schließen ..."
