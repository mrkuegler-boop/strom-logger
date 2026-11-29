#!/usr/bin/env python3
"""Erzeugt Beispiel-Messwerte (3 Tage, Minutentakt) in testdaten/strom-2026-11.csv."""
import csv
import math
import os
import random
from datetime import datetime, timedelta

random.seed(42)
ORDNER = os.path.join(os.path.dirname(os.path.abspath(__file__)), "testdaten")
os.makedirs(ORDNER, exist_ok=True)
START = datetime(2026, 11, 21, 0, 0)
TAGE = 3
GERAETE = ["3D Drucker", "Kühlschrank", "Kaffeemaschine"]


def kuehlschrank(i, zustand):
    # abwechselnd ca. 12 min an (30-80 W), ca. 25 min aus (0 W)
    if zustand["rest"] <= 0:
        zustand["an"] = not zustand["an"]
        zustand["rest"] = random.randint(10, 14) if zustand["an"] else random.randint(22, 28)
    zustand["rest"] -= 1
    return round(random.uniform(30, 80), 1) if zustand["an"] else 0.0


def kaffee(t):
    m = t.hour * 60 + t.minute
    if m in (6 * 60 + 45, 6 * 60 + 46, 6 * 60 + 47, 7 * 60 + 10, 7 * 60 + 11) or m in (14 * 60, 14 * 60 + 1):
        return round(random.uniform(1150, 1250), 1)
    return round(random.uniform(0.4, 1.2), 1)


def drucker(t):
    tag = (t - START).days
    m = t.hour * 60 + t.minute
    laeufe = {0: (10 * 60, 16 * 60 + 30), 1: (20 * 60, 23 * 60 + 40), 2: (8 * 60, 13 * 60)}
    a, b = laeufe[tag]
    if a <= m < b:
        return round(150 + 120 * math.sin(m / 3.0) ** 2 + random.uniform(-40, 40), 1)
    return round(random.uniform(0.6, 1.0), 1)


def main():
    zaehler = {g: random.uniform(50, 400) for g in GERAETE}
    kz = {"an": False, "rest": 5}
    pfad = os.path.join(ORDNER, "strom-2026-11.csv")
    with open(pfad, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(["zeit", "geraet", "watt", "volt", "ampere", "kwh_zaehler"])
        for i in range(TAGE * 1440):
            t = START + timedelta(minutes=i)
            # Lücke: Tag 2, 14:00-14:09 gar keine Messung (Test der Lückenbegrenzung)
            if t.day == 22 and t.hour == 14 and t.minute < 10:
                continue
            werte = {"3D Drucker": drucker(t), "Kühlschrank": kuehlschrank(i, kz), "Kaffeemaschine": kaffee(t)}
            for g in GERAETE:
                wa = werte[g]
                zaehler[g] += wa / 1000 / 60
                volt = round(random.uniform(229, 233), 1)
                amp = "%.3f" % (wa / volt)
                watt = "%g" % wa
                # gelegentlich "nicht verfügbar" -> leere Zelle
                if g == "Kühlschrank" and i % 997 == 5:
                    watt = volt_s = amp = ""
                    kwh = ""
                    volt_out = ""
                else:
                    volt_out = "%g" % volt
                    kwh = "%.3f" % zaehler[g]
                w.writerow([t.isoformat(timespec="seconds") + "+01:00", g, watt, volt_out, amp, kwh])
    print("Testdaten geschrieben:", pfad)


if __name__ == "__main__":
    main()
