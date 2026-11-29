#!/usr/bin/env python3
"""Baut Balkon-Thermometer.xlsx aus den Balkon-CSV-Dateien (daten/balkon-JJJJ-MM.csv).
Messwerte-Blatt = Rohdaten, Tage/Monate = Excel-Formeln (MINIFS/MAXIFS/AVERAGEIFS), Übersicht = Kennzahlen + Diagramme.
Werte vor "ab" (geraete.json, Abschnitt balkon) werden ignoriert."""
import csv
import glob
import json
import os
from datetime import date, datetime

from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

HIER = os.path.dirname(os.path.abspath(__file__))
GERAETE_JSON = os.path.join(os.path.dirname(HIER), "pi", "geraete.json")
if not os.path.exists(GERAETE_JSON):   # Vorlage, falls keine eigene Konfiguration da ist
    GERAETE_JSON = os.path.join(os.path.dirname(HIER), "pi", "geraete.example.json")
DUNKEL, HELL, GRAU = "1F4E5F", "E8F1F3", "6B7B83"
DUENN = Side(style="thin", color="C9D6DA")
RAHMEN = Border(left=DUENN, right=DUENN, top=DUENN, bottom=DUENN)
GRAD, PROZ = '0.0 "°C"', '0 "%"'


def lesen(ordner):
    ab = None
    try:
        with open(GERAETE_JSON, encoding="utf-8") as f:
            a = json.load(f).get("balkon", {}).get("ab")
        ab = datetime.fromisoformat(a).replace(tzinfo=None) if a else None
    except (OSError, ValueError):
        pass
    zeilen = []
    for pfad in sorted(glob.glob(os.path.join(ordner, "balkon-*.csv"))):
        with open(pfad, encoding="utf-8", newline="") as fh:
            for z in csv.DictReader(fh):
                try:
                    t = datetime.fromisoformat(z["zeit"]).replace(tzinfo=None, second=0, microsecond=0)
                except (KeyError, ValueError):
                    continue
                if ab and t < ab:
                    continue
                f = lambda k: float(z[k]) if (z.get(k) or "").strip() else None
                zeilen.append((t, f("temperatur"), f("luftfeuchte"), f("batterie")))
    zeilen.sort(key=lambda r: r[0])
    return zeilen


def kopf(ws, zeile, texte, breiten):
    for i, (t, b) in enumerate(zip(texte, breiten), 1):
        c = ws.cell(row=zeile, column=i, value=t)
        c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=DUNKEL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); c.border = RAHMEN
        ws.column_dimensions[L(i)].width = b
    ws.row_dimensions[zeile].height = 30


def bauen(zeilen, ziel):
    wb = Workbook()
    ue = wb.active; ue.title = "Übersicht"
    mw = wb.create_sheet("Messwerte"); tg = wb.create_sheet("Tage"); mo = wb.create_sheet("Monate")
    n = len(zeilen); last = n + 1

    kopf(mw, 1, ["Zeit", "Temperatur", "Luftfeuchte", "Batterie"], [20, 14, 14, 12])
    for i, (t, a, f, b) in enumerate(zeilen, 2):
        mw.cell(i, 1, t).number_format = "DD.MM.YYYY HH:MM"
        mw.cell(i, 2, a).number_format = GRAD; mw.cell(i, 3, f).number_format = PROZ; mw.cell(i, 4, b).number_format = PROZ
    mw.freeze_panes = "A2"
    T, F = "Messwerte!$B$2:$B$%d" % last, "Messwerte!$C$2:$C$%d" % last
    Z = "Messwerte!$A$2:$A$%d" % last

    def zeitraum(blatt, schluessel_liste, titel):
        kopf(blatt, 1, [titel, "Tiefstwert", "Ø Temperatur", "Höchstwert", "Ø Luftfeuchte", "Messungen"], [16, 13, 14, 13, 14, 12])
        for r, k in enumerate(schluessel_liste, 2):
            blatt.cell(r, 1, k).number_format = "DD.MM.YYYY" if titel == "Tag" else "MM.YYYY"
            ref = "$A%d" % r
            bed = '%s,">="&%s,%s,"<"&%s' % (Z, ref, Z, ("%s" % bis_ref(blatt, r, titel)))
            blatt.cell(r, 2, "=IFERROR(_xlfn.MINIFS(%s,%s),\"\")" % (T, bed)).number_format = GRAD
            blatt.cell(r, 3, "=IFERROR(AVERAGEIFS(%s,%s),\"\")" % (T, bed)).number_format = GRAD
            blatt.cell(r, 4, "=IFERROR(_xlfn.MAXIFS(%s,%s),\"\")" % (T, bed)).number_format = GRAD
            blatt.cell(r, 5, "=IFERROR(AVERAGEIFS(%s,%s),\"\")" % (F, bed)).number_format = PROZ
            blatt.cell(r, 6, "=COUNTIFS(%s)" % bed)
            for c in range(1, 7):
                blatt.cell(r, c).border = RAHMEN
                if r % 2 == 0: blatt.cell(r, c).fill = PatternFill("solid", fgColor=HELL)
        blatt.freeze_panes = "A2"

    def bis_ref(blatt, r, titel):
        return "$A%d+1" % r if titel == "Tag" else "EDATE($A%d,1)" % r

    tage = sorted({r[0].date() for r in zeilen}) if zeilen else []
    monate = sorted({r[0].date().replace(day=1) for r in zeilen}) if zeilen else []
    zeitraum(tg, tage, "Tag"); zeitraum(mo, monate, "Monat")

    ue["A1"] = "Balkon-Thermometer"; ue["A1"].font = Font(bold=True, size=18, color=DUNKEL)
    ue["A2"] = ("Stand: " + zeilen[-1][0].strftime("%d.%m.%Y %H:%M") + " · %d Messungen seit %s" % (n, zeilen[0][0].strftime("%d.%m.%Y"))) if zeilen else "Noch keine Messwerte"
    ue["A2"].font = Font(color=GRAU)
    kn = [("Aktuell", "=INDEX(%s,%d)" % (T, n), "=INDEX(%s,%d)" % (F, n)),
          ("Höchstwert (gesamt)", "=MAX(%s)" % T, "=MAX(%s)" % F),
          ("Tiefstwert (gesamt)", "=MIN(%s)" % T, "=MIN(%s)" % F),
          ("Durchschnitt (gesamt)", "=AVERAGE(%s)" % T, "=AVERAGE(%s)" % F)]
    kopf(ue, 4, ["Kennzahl", "Temperatur", "Luftfeuchte"], [26, 16, 16])
    if zeilen:
        for r, (t, a, f) in enumerate(kn, 5):
            ue.cell(r, 1, t).border = RAHMEN
            ue.cell(r, 2, a).number_format = GRAD; ue.cell(r, 3, f).number_format = PROZ
            for c in (2, 3): ue.cell(r, c).border = RAHMEN
        if len(tage) >= 1:
            for titel, spalten, anker, ref_blatt, rows in (("Temperatur pro Tag", (2, 3, 4), "A11", tg, len(tage)),):
                ch = LineChart(); ch.title = titel; ch.height, ch.width = 8, 18
                ch.add_data(Reference(ref_blatt, min_col=2, max_col=4, min_row=1, max_row=rows + 1), titles_from_data=True)
                ch.set_categories(Reference(ref_blatt, min_col=1, min_row=2, max_row=rows + 1))
                ch.y_axis.title = "°C"; ch.x_axis.number_format = "DD.MM."; ch.x_axis.delete = False; ch.y_axis.delete = False
                ue.add_chart(ch, anker)
            ch2 = LineChart(); ch2.title = "Luftfeuchte pro Tag (Ø)"; ch2.height, ch2.width = 8, 18
            ch2.add_data(Reference(tg, min_col=5, min_row=1, max_row=len(tage) + 1), titles_from_data=True)
            ch2.set_categories(Reference(tg, min_col=1, min_row=2, max_row=len(tage) + 1))
            ch2.x_axis.number_format = "DD.MM."; ch2.x_axis.delete = False; ch2.y_axis.delete = False
            ue.add_chart(ch2, "A28")
    wb.save(ziel)
    return {"messungen": n, "tage": len(tage), "monate": len(monate)}
