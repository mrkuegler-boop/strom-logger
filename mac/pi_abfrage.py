#!/usr/bin/env python3
"""Pi-Abfrage: holt die Messwerte (Strom + Balkon-Thermometer) vom Raspberry Pi (HTTP, ohne Passwort),
sichert die Rohdaten und baut beide Excel-Dateien neu.

  python3 pi_abfrage.py            # alles
  python3 pi_abfrage.py --offline  # nur mit der lokalen Kopie arbeiten
Ergebnis im Ordner strom-logger/: Stromverbrauch.xlsx, Balkon-Thermometer.xlsx; Rohdaten: mac/daten/
"""
import argparse
import os
import re
import sys
import urllib.request

import excel_bauen as strom
import balkon_excel as balkon

PROJEKT = strom.PROJEKT


def holen():
    os.makedirs(strom.ORDNER_DATEN, exist_ok=True)
    print("Hole Dateiliste von %s ..." % strom.PI_URL)
    try:
        with urllib.request.urlopen(strom.PI_URL, timeout=10) as r:
            html = r.read().decode("utf-8", "replace")
    except Exception as e:
        print("WARNUNG: Pi nicht erreichbar (%s). Nutze die lokale Kopie." % e)
        return False
    namen = sorted(set(re.findall(r'href="((?:strom|balkon)-\d{4}-\d{2}\.csv)"', html)))
    for n in namen:
        with urllib.request.urlopen(strom.PI_URL + n, timeout=60) as r:
            daten = r.read()
        with open(os.path.join(strom.ORDNER_DATEN, n), "wb") as f:
            f.write(daten)
        print("  geladen: %s (%d KB)" % (n, max(1, len(daten) // 1024)))
    return True


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--offline", action="store_true")
    a = ap.parse_args()
    if not a.offline:
        holen()
    fehler = 0
    zeilen = strom.csv_lesen(strom.ORDNER_DATEN)
    if zeilen:
        ziel = os.path.join(PROJEKT, "Stromverbrauch.xlsx")
        try:
            info = strom.excel_bauen(zeilen, strom.geraete_reihenfolge(zeilen), ziel)
            print("Strom-Excel: %s (%d Zeitpunkte, %d Tage)" % (ziel, info["N"], info["tage"]))
        except PermissionError:
            print("Stromverbrauch.xlsx ist in Excel geöffnet – bitte schließen."); fehler = 1
    else:
        print("Keine Strom-Messwerte gefunden."); fehler = 1
    bz = balkon.lesen(strom.ORDNER_DATEN)
    if bz:
        ziel = os.path.join(PROJEKT, "Balkon-Thermometer.xlsx")
        try:
            info = balkon.bauen(bz, ziel)
            print("Balkon-Excel: %s (%d Messungen, %d Tage)" % (ziel, info["messungen"], info["tage"]))
        except PermissionError:
            print("Balkon-Thermometer.xlsx ist in Excel geöffnet – bitte schließen."); fehler = 1
    else:
        print("Keine Balkon-Messwerte gefunden."); fehler = 1
    sys.exit(fehler)


if __name__ == "__main__":
    main()
