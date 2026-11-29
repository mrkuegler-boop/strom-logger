#!/usr/bin/env python3
"""Holt die CSV-Dateien vom Pi und baut daraus die Excel-Datei Stromverbrauch.xlsx.

Aufruf:
  python3 excel_bauen.py               # vom Pi holen, Excel bauen
  python3 excel_bauen.py --offline     # nur die lokale Kopie in daten/ nutzen
  python3 excel_bauen.py --offline --testdaten   # Beispieldaten -> Stromverbrauch-TEST.xlsx

Alle Berechnungen (Verbrauch, Kosten, Summen) macht Excel selbst per Formel.
"""
import argparse
import csv
import glob
import json
import os
import re
import sys
import urllib.request
from datetime import datetime

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference, Series
from openpyxl.chart.series import SeriesLabel
from openpyxl.chart.data_source import StrRef
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName

HIER = os.path.dirname(os.path.abspath(__file__))
PROJEKT = os.path.dirname(HIER)
PI_URL = os.environ.get("STROMLOG_PI_URL", "http://raspberrypi.local:8091/daten/")
ORDNER_DATEN = os.path.join(HIER, "daten")
ORDNER_TEST = os.path.join(HIER, "testdaten")
GERAETE_JSON = os.path.join(PROJEKT, "pi", "geraete.json")
if not os.path.exists(GERAETE_JSON):   # Vorlage, falls keine eigene Konfiguration da ist
    GERAETE_JSON = os.path.join(PROJEKT, "pi", "geraete.example.json")

# ---- Farbschema (ruhig, einheitlich) ----
DUNKEL = "1F4E5F"      # Kopfzeilen, Titel
MITTEL = "2E7D8C"
HELL = "E8F1F3"        # Kacheln, Zebra
EINGABE = "FFF4CC"     # Eingabezellen
GRAU = "6B7B83"
GERAETE_FARBEN = ["2E7D8C", "3B6FB6", "E0A030", "7A5C99", "5E9E5A", "C4584C"]

KWH = '#,##0.000 "kWh"'
EURO = '#,##0.00 "€"'
DATUM = "DD.MM.YYYY"
ZEIT = "DD.MM.YYYY HH:MM"
PROZENT = "0.0%"
WATT = '#,##0.0 "W"'

DUENN = Side(style="thin", color="C9D6DA")
RAHMEN = Border(left=DUENN, right=DUENN, top=DUENN, bottom=DUENN)


# ------------------------------------------------------------------ Daten holen
def vom_pi_holen():
    os.makedirs(ORDNER_DATEN, exist_ok=True)
    print("Hole Dateiliste von %s ..." % PI_URL)
    try:
        with urllib.request.urlopen(PI_URL, timeout=10) as r:
            html = r.read().decode("utf-8", "replace")
        namen = sorted(set(re.findall(r'href="(strom-\d{4}-\d{2}\.csv)"', html)))
        for n in namen:
            with urllib.request.urlopen(PI_URL + n, timeout=60) as r:
                daten = r.read()
            with open(os.path.join(ORDNER_DATEN, n), "wb") as f:
                f.write(daten)
            print("  geladen: %s (%d KB)" % (n, len(daten) // 1024))
        if not namen:
            print("  Keine CSV-Dateien auf dem Pi gefunden.")
    except Exception as e:
        print("WARNUNG: Pi nicht erreichbar (%s). Nutze die lokale Kopie." % e)


def csv_lesen(ordner):
    """Gibt Liste von (zeit_naiv_auf_minute, geraet, watt, volt, ampere, kwh) zurueck (Leerwerte = None)."""
    def f(s):
        s = (s or "").strip()
        try:
            return float(s) if s else None
        except ValueError:
            return None

    zeilen = []
    for pfad in sorted(glob.glob(os.path.join(ordner, "strom-*.csv"))):
        with open(pfad, encoding="utf-8", newline="") as fh:
            for z in csv.DictReader(fh):
                try:
                    t = datetime.fromisoformat(z["zeit"])
                except (KeyError, ValueError):
                    continue
                t = t.replace(tzinfo=None, second=0, microsecond=0)  # lokale Uhrzeit, auf Minute
                zeilen.append((t, z["geraet"], f(z.get("watt")), f(z.get("volt")),
                               f(z.get("ampere")), f(z.get("kwh_zaehler"))))
    zeilen.sort(key=lambda x: (x[0], x[1]))
    return zeilen


def geraete_reihenfolge(zeilen):
    namen = []
    try:
        with open(GERAETE_JSON, encoding="utf-8") as fh:
            namen = [g["name"] for g in json.load(fh)["geraete"]]
    except OSError:
        pass
    vorhanden = {z[1] for z in zeilen}
    namen = [n for n in namen if n in vorhanden]
    namen += sorted(vorhanden - set(namen))
    return namen


# ------------------------------------------------------------------ Formatierung
def kopf(ws, zeile, texte, breiten=None):
    for i, t in enumerate(texte, 1):
        c = ws.cell(row=zeile, column=i, value=t)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=DUNKEL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = RAHMEN
    ws.row_dimensions[zeile].height = 32
    if breiten:
        for i, b in enumerate(breiten, 1):
            ws.column_dimensions[L(i)].width = b


def formatiere(ws, von_zeile, bis_zeile, formate, rahmen=True, zebra=True):
    for r in range(von_zeile, bis_zeile + 1):
        for col, fmt in formate.items():
            c = ws.cell(row=r, column=col)
            c.number_format = fmt
            if rahmen:
                c.border = RAHMEN
            if zebra and r % 2 == 0:
                c.fill = PatternFill("solid", fgColor=HELL)


# ------------------------------------------------------------------ Excel bauen
def excel_bauen(zeilen, namen, ziel):
    n = len(namen)
    wb = Workbook()
    ws_u = wb.active
    ws_u.title = "Übersicht"
    ws_e = wb.create_sheet("Einstellungen")
    ws_m = wb.create_sheet("Messwerte")
    ws_t = wb.create_sheet("Tage")
    ws_mo = wb.create_sheet("Monate")
    ws_r = wb.create_sheet("Rohdaten")
    for w, farbe in ((ws_u, DUNKEL), (ws_e, "E0A030"), (ws_m, MITTEL), (ws_t, MITTEL), (ws_mo, MITTEL), (ws_r, GRAU)):
        w.sheet_properties.tabColor = farbe
        w.sheet_view.showGridLines = False

    # ---------- Einstellungen
    ws_e["A1"] = "Einstellungen"
    ws_e["A1"].font = Font(size=16, bold=True, color=DUNKEL)
    ws_e["A3"], ws_e["B3"] = "Strompreis (€/kWh)", 0.30
    ws_e["A4"], ws_e["B4"] = "Max. Lücke (Minuten)", 5
    ws_e["C3"] = "Alle Kosten in dieser Datei rechnen mit diesem Wert. Gelbe Zellen dürfen geändert werden."
    ws_e["C4"] = ("Verbrauch kommt aus dem kWh-Zähler von Home Assistant (genau, auch über Lücken). "
                  "Nur wenn ein Zählerstand fehlt, rechnet Excel Watt × Zeit; dann gilt diese Obergrenze pro Lücke.")
    for z in (3, 4):
        ws_e.cell(row=z, column=1).font = Font(bold=True)
        ws_e.cell(row=z, column=1).border = RAHMEN
        b = ws_e.cell(row=z, column=2)
        b.fill = PatternFill("solid", fgColor=EINGABE)
        b.border = Border(left=Side(style="medium", color="E0A030"), right=Side(style="medium", color="E0A030"),
                          top=Side(style="medium", color="E0A030"), bottom=Side(style="medium", color="E0A030"))
        b.font = Font(bold=True, size=12)
        ws_e.cell(row=z, column=3).font = Font(italic=True, color=GRAU)
    ws_e["B3"].number_format = '0.000 "€/kWh"'
    ws_e["B4"].number_format = '0 "min"'
    ws_e.column_dimensions["A"].width = 26
    ws_e.column_dimensions["B"].width = 16
    ws_e.column_dimensions["C"].width = 100
    wb.defined_names["Strompreis"] = DefinedName("Strompreis", attr_text="Einstellungen!$B$3")
    wb.defined_names["MaxLuecke"] = DefinedName("MaxLuecke", attr_text="Einstellungen!$B$4")

    # ---------- Rohdaten (Langformat)
    kopf(ws_r, 1, ["Zeit", "Gerät", "Watt", "Volt", "Ampere", "kWh-Zähler"], [20, 20, 12, 12, 12, 16])
    for i, (t, g, w, v, a, k) in enumerate(zeilen, 2):
        ws_r.cell(row=i, column=1, value=t).number_format = ZEIT
        ws_r.cell(row=i, column=2, value=g)
        ws_r.cell(row=i, column=3, value=w).number_format = "0.0"
        ws_r.cell(row=i, column=4, value=v).number_format = "0.0"
        ws_r.cell(row=i, column=5, value=a).number_format = "0.000"
        ws_r.cell(row=i, column=6, value=k).number_format = "0.000"
    ws_r.freeze_panes = "A2"
    ws_r.auto_filter.ref = "A1:F%d" % max(2, len(zeilen) + 1)

    # ---------- Messwerte (breit, eine Zeile je Minute)
    zeiten = sorted({z[0] for z in zeilen})
    watt = {(z[0], z[1]): z[2] for z in zeilen}
    zaehler = {(z[0], z[1]): z[5] for z in zeilen}
    N = len(zeiten)
    last = N + 1                      # letzte Datenzeile
    cW = [4 + i for i in range(n)]    # Spalten Watt (ab D)
    cZ = [4 + n + i for i in range(n)]  # Spalten kWh-Zählerstand aus Home Assistant
    cDt = 4 + 2 * n                   # Spalte Δt
    cK = [5 + 2 * n + i for i in range(n)]  # Spalten kWh im Intervall
    kopf(ws_m, 1, ["Zeit", "Datum", "Monat"] + ["%s (W)" % g for g in namen] +
         ["%s Zähler (kWh)" % g for g in namen] + ["Δt (Stunden)"] +
         ["%s (kWh)" % g for g in namen], [18, 12, 10] + [14] * n + [14] * n + [12] + [14] * n)
    for i, t in enumerate(zeiten):
        r = i + 2
        ws_m.cell(row=r, column=1, value=t).number_format = ZEIT
        ws_m.cell(row=r, column=2, value="=INT(A%d)" % r).number_format = DATUM
        ws_m.cell(row=r, column=3, value='=YEAR(A%d)&"-"&TEXT(MONTH(A%d),"00")' % (r, r))
        for j, g in enumerate(namen):
            w = watt.get((t, g))
            c = ws_m.cell(row=r, column=cW[j], value=w)
            c.number_format = "0.0"
            ws_m.cell(row=r, column=cZ[j], value=zaehler.get((t, g))).number_format = "0.000"
        if r < last:
            ws_m.cell(row=r, column=cDt, value="=MIN((A%d-A%d)*24,MaxLuecke/60)" % (r + 1, r))
        else:
            ws_m.cell(row=r, column=cDt, value="=1/60")
        ws_m.cell(row=r, column=cDt).number_format = "0.0000"
        for j in range(n):
            # Verbrauch im Intervall: Differenz des HA-kWh-Zählers bis zur nächsten Messung.
            # Fehlt ein Zählerstand oder fällt er (Zähler zurückgesetzt), dann Ersatz: Watt × Δt.
            w_dt = "N(%s%d)/1000*$%s%d" % (L(cW[j]), r, L(cDt), r)
            if r < last:
                z, z2 = "%s%d" % (L(cZ[j]), r), "%s%d" % (L(cZ[j]), r + 1)
                f = "=IF(AND(ISNUMBER(%s),ISNUMBER(%s),%s>=%s),%s-%s,%s)" % (z, z2, z2, z, z2, z, w_dt)
            else:
                f = "=" + w_dt
            ws_m.cell(row=r, column=cK[j], value=f).number_format = "0.00000"
    ws_m.freeze_panes = "D2"

    def rng(col, sheet="Messwerte"):
        return "%s!$%s$2:$%s$%d" % (sheet, L(col), L(col), last)

    # ---------- Tage
    tage = sorted({t.date() for t in zeiten})
    nt = len(tage)
    tl = nt + 1
    # Spalten: A Datum | B.. kWh je Gerät | Summe kWh | Kosten je Gerät | Kosten gesamt
    tK = [2 + i for i in range(n)]
    tS = 2 + n
    tE = [3 + n + i for i in range(n)]
    tG = 3 + 2 * n
    kopf(ws_t, 1, ["Datum"] + ["%s (kWh)" % g for g in namen] + ["Summe (kWh)"] +
         ["%s (€)" % g for g in namen] + ["Kosten gesamt (€)"], [14] + [14] * n + [14] + [14] * n + [16])
    for i, d in enumerate(tage):
        r = i + 2
        ws_t.cell(row=r, column=1, value=datetime(d.year, d.month, d.day))
        for j in range(n):
            ws_t.cell(row=r, column=tK[j], value="=SUMIFS(%s,%s,$A%d)" % (rng(cK[j]), rng(2), r))
            ws_t.cell(row=r, column=tE[j], value="=%s%d*Strompreis" % (L(tK[j]), r))
        ws_t.cell(row=r, column=tS, value="=SUM(%s%d:%s%d)" % (L(tK[0]), r, L(tK[-1]), r))
        ws_t.cell(row=r, column=tG, value="=%s%d*Strompreis" % (L(tS), r))
    fm = {1: DATUM, tS: KWH, tG: EURO}
    fm.update({c: KWH for c in tK})
    fm.update({c: EURO for c in tE})
    formatiere(ws_t, 2, tl, fm)
    ws_t.freeze_panes = "B2"

    # ---------- Monate
    monate = sorted({(d.year, d.month) for d in tage})
    nm = len(monate)
    ml = nm + 1
    # Spalten: A Monat(Datum) | B Monat(Text) | C.. kWh | Summe | Kosten je Gerät | Kosten ges. | Tage | Ø/Tag | Hochrechnung
    mK = [3 + i for i in range(n)]
    mS = 3 + n
    mE = [4 + n + i for i in range(n)]
    mG = 4 + 2 * n
    mT, mD, mH = mG + 1, mG + 2, mG + 3
    kopf(ws_mo, 1, ["Monat", "Monat (Text)"] + ["%s (kWh)" % g for g in namen] + ["Summe (kWh)"] +
         ["%s (€)" % g for g in namen] + ["Kosten gesamt (€)", "Tage mit Daten", "Ø Kosten pro Tag (€)",
                                         "Hochrechnung Jahr (€)"], [14, 12] + [14] * n + [14] + [14] * n + [16, 12, 16, 18])
    for i, (y, m) in enumerate(monate):
        r = i + 2
        ws_mo.cell(row=r, column=1, value=datetime(y, m, 1))
        ws_mo.cell(row=r, column=2, value='=YEAR(A%d)&"-"&TEXT(MONTH(A%d),"00")' % (r, r))
        for j in range(n):
            ws_mo.cell(row=r, column=mK[j],
                       value='=SUMIFS(%s,%s,">="&$A%d,%s,"<"&EDATE($A%d,1))' % (rng(cK[j]), rng(2), r, rng(2), r))
            ws_mo.cell(row=r, column=mE[j], value="=%s%d*Strompreis" % (L(mK[j]), r))
        ws_mo.cell(row=r, column=mS, value="=SUM(%s%d:%s%d)" % (L(mK[0]), r, L(mK[-1]), r))
        ws_mo.cell(row=r, column=mG, value="=%s%d*Strompreis" % (L(mS), r))
        ws_mo.cell(row=r, column=mT, value='=COUNTIFS(Tage!$A$2:$A$%d,">="&$A%d,Tage!$A$2:$A$%d,"<"&EDATE($A%d,1))' % (tl, r, tl, r))
        ws_mo.cell(row=r, column=mD, value="=IF(%s%d=0,0,%s%d/%s%d)" % (L(mT), r, L(mG), r, L(mT), r))
        ws_mo.cell(row=r, column=mH, value="=%s%d*365" % (L(mD), r))
    fm = {1: "MMMM YYYY", mS: KWH, mG: EURO, mT: "0", mD: EURO, mH: EURO}
    fm.update({c: KWH for c in mK})
    fm.update({c: EURO for c in mE})
    formatiere(ws_mo, 2, ml, fm)
    for r in range(2, ml + 1):
        ws_mo.cell(row=r, column=2).border = RAHMEN
    ws_mo.freeze_panes = "C2"

    # ---------- Übersicht
    u = ws_u
    for i, b in enumerate([22, 16, 16, 16, 16, 16, 16, 16], 1):
        u.column_dimensions[L(i)].width = b
    u["A1"] = "Stromverbrauch"
    u["A1"].font = Font(size=22, bold=True, color=DUNKEL)
    u.row_dimensions[1].height = 34
    u["A2"] = "Zeitraum:"
    u["A2"].font = Font(color=GRAU)
    u["B2"] = "=MIN(%s)" % rng(1)
    u["C2"] = "bis"
    u["D2"] = "=MAX(%s)" % rng(1)
    for c in ("B2", "D2"):
        u[c].number_format = ZEIT
        u[c].font = Font(bold=True, color=DUNKEL)
        u[c].alignment = Alignment(horizontal="center")
    u["C2"].alignment = Alignment(horizontal="center")
    u["C2"].font = Font(color=GRAU)

    tabelle0 = 9                    # Kopfzeile der Gerätetabelle
    g1, gn = tabelle0 + 1, tabelle0 + n
    gs = gn + 1                     # Summenzeile
    kacheln = [
        ("Gesamtverbrauch", "=SUM(Tage!$%s$2:$%s$%d)" % (L(tS), L(tS), tl), KWH),
        ("Gesamtkosten", "=SUM(Tage!$%s$2:$%s$%d)" % (L(tG), L(tG), tl), EURO),
        ("Ø Kosten pro Tag", "=IF(COUNT(Tage!$A$2:$A$%d)=0,0,C5/COUNT(Tage!$A$2:$A$%d))" % (tl, tl), EURO),
        ("Hochrechnung pro Jahr (aktueller Monat)", "=INDEX(Monate!$%s$2:$%s$%d,COUNT(Monate!$A$2:$A$%d))" % (L(mH), L(mH), ml, ml), EURO),
    ]
    for i, (titel, formel, fmt) in enumerate(kacheln):
        c0 = 1 + i * 2
        # erste Kachel A-B, dann C-D ... Formelverweise passen sich unten an
        u.merge_cells(start_row=4, start_column=c0, end_row=4, end_column=c0 + 1)
        u.merge_cells(start_row=5, start_column=c0, end_row=5, end_column=c0 + 1)
        t = u.cell(row=4, column=c0, value=titel)
        t.font = Font(size=10, color=GRAU, bold=True)
        t.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        v = u.cell(row=5, column=c0, value=formel)
        v.number_format = fmt
        v.font = Font(size=18, bold=True, color=DUNKEL)
        v.alignment = Alignment(horizontal="center", vertical="center")
        for rr in (4, 5):
            for cc in (c0, c0 + 1):
                u.cell(row=rr, column=cc).fill = PatternFill("solid", fgColor=HELL)
        u.cell(row=4, column=c0).border = Border(top=Side(style="medium", color=MITTEL))
        u.cell(row=4, column=c0 + 1).border = Border(top=Side(style="medium", color=MITTEL))
    u.row_dimensions[4].height = 30
    u.row_dimensions[5].height = 34

    u["A7"] = "Verbrauch je Gerät"
    u["A7"].font = Font(size=13, bold=True, color=DUNKEL)
    kopf(u, tabelle0, ["Gerät", "Verbrauch", "Kosten", "Anteil", "Ø Leistung", "Max. Leistung"])
    for j, g in enumerate(namen):
        r = g1 + j
        u.cell(row=r, column=1, value=g).font = Font(bold=True, color=GERAETE_FARBEN[j % len(GERAETE_FARBEN)])
        u.cell(row=r, column=2, value="=SUM(Tage!$%s$2:$%s$%d)" % (L(tK[j]), L(tK[j]), tl))
        u.cell(row=r, column=3, value="=B%d*Strompreis" % r)
        u.cell(row=r, column=4, value="=IF($B$%d=0,0,B%d/$B$%d)" % (gs, r, gs))
        u.cell(row=r, column=5, value="=IF(COUNT(%s)=0,0,AVERAGE(%s))" % (rng(cW[j]), rng(cW[j])))
        u.cell(row=r, column=6, value="=MAX(%s)" % rng(cW[j]))
    u.cell(row=gs, column=1, value="Gesamt").font = Font(bold=True)
    u.cell(row=gs, column=2, value="=SUM(B%d:B%d)" % (g1, gn))
    u.cell(row=gs, column=3, value="=SUM(C%d:C%d)" % (g1, gn))
    u.cell(row=gs, column=4, value="=SUM(D%d:D%d)" % (g1, gn))
    for r in range(g1, gs + 1):
        u.cell(row=r, column=1).border = RAHMEN
        for col, fmt in ((2, KWH), (3, EURO), (4, PROZENT), (5, WATT), (6, WATT)):
            c = u.cell(row=r, column=col)
            c.number_format = fmt
            c.border = RAHMEN
        if r == gs:
            for col in range(1, 7):
                u.cell(row=r, column=col).font = Font(bold=True)
                u.cell(row=r, column=col).fill = PatternFill("solid", fgColor=HELL)

    # ---------- Diagramme
    def serie(ws_daten, col, von, bis, name_zelle, farbe, kategorien, linie=False):
        s = Series(Reference(ws_daten, min_col=col, min_row=von, max_row=bis), title=None)
        s.tx = SeriesLabel(strRef=StrRef(name_zelle))
        if linie:
            s.graphicalProperties.line.solidFill = farbe
            s.graphicalProperties.line.width = 15000
            s.smooth = False
            s.marker.symbol = "none"
        else:
            s.graphicalProperties.solidFill = farbe
            s.graphicalProperties.line.solidFill = farbe
        return s

    def namezelle(j):
        return "'Übersicht'!$A$%d" % (g1 + j)

    from openpyxl.chart.title import title_maker
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties

    def titel(ch, text):
        # Titel ueber dem Diagramm, ueberlappt die Zeichenflaeche nicht
        t = title_maker(text)
        t.overlay = False
        ch.title = t

    def achsen(ch, x_titel=None, y_titel=None):
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        ch.x_axis.title = x_titel
        ch.y_axis.title = y_titel
        # Legende unten, mit eigenem Platz (nicht ueber den Achsenbeschriftungen)
        if ch.legend is not None:
            ch.legend.position = "b"
            ch.legend.overlay = False
        # dezente Gitternetzlinien
        if ch.y_axis.majorGridlines is not None:
            ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="D9D9D9"))

    # (a) kWh pro Tag je Gerät, gestapelt
    ca = BarChart()
    ca.type, ca.grouping, ca.overlap = "col", "stacked", 100
    titel(ca, "Verbrauch pro Tag (kWh)")
    kat_t = Reference(ws_t, min_col=1, min_row=2, max_row=tl)
    for j in range(n):
        ca.series.append(serie(ws_t, tK[j], 2, tl, namezelle(j), GERAETE_FARBEN[j % len(GERAETE_FARBEN)], kat_t))
    ca.set_categories(kat_t)
    achsen(ca, None, "kWh")
    ca.x_axis.number_format = "DD.MM."
    ca.y_axis.number_format = "0.0"
    ca.width, ca.height = 21.5, 8.5
    u.add_chart(ca, "A%d" % (gs + 3))

    # (b) Kosten je Gerät (Kreis)
    cb = PieChart()
    titel(cb, "Kostenanteil je Gerät")
    cb.add_data(Reference(u, min_col=3, min_row=g1, max_row=gn), titles_from_data=False)
    cb.set_categories(Reference(u, min_col=1, min_row=g1, max_row=gn))
    from openpyxl.chart.series import DataPoint
    for j in range(n):
        dp = DataPoint(idx=j)
        dp.graphicalProperties.solidFill = GERAETE_FARBEN[j % len(GERAETE_FARBEN)]
        cb.series[0].dPt.append(dp)
    from openpyxl.chart.label import DataLabelList
    cb.dataLabels = DataLabelList()
    cb.dataLabels.showPercent = True
    cb.dataLabels.showVal = cb.dataLabels.showCatName = cb.dataLabels.showSerName = cb.dataLabels.showLeaderLines = False
    cb.legend.position = "b"
    cb.legend.overlay = False
    cb.width, cb.height = 10.6, 8.5
    zeile_b = gs + 3 + 18
    u.add_chart(cb, "A%d" % zeile_b)

    # (d) Kosten pro Monat
    cd = BarChart()
    cd.type = "col"
    titel(cd, "Kosten pro Monat (€)")
    s = Series(Reference(ws_mo, min_col=mG, min_row=2, max_row=ml), title="Kosten gesamt")
    s.graphicalProperties.solidFill = MITTEL
    cd.series.append(s)
    cd.set_categories(Reference(ws_mo, min_col=2, min_row=2, max_row=ml))
    achsen(cd, None, None)
    cd.legend = None
    cd.y_axis.number_format = "0.00"
    cd.width, cd.height = 10.6, 8.5
    u.add_chart(cd, "E%d" % zeile_b)

    # (c) Leistung der letzten 24 h
    von = max(2, last - 1439)
    cc = LineChart()
    titel(cc, "Leistung der letzten 24 Stunden (W)")
    kat_m = Reference(ws_m, min_col=1, min_row=von, max_row=last)
    for j in range(n):
        cc.series.append(serie(ws_m, cW[j], von, last, namezelle(j), GERAETE_FARBEN[j % len(GERAETE_FARBEN)], kat_m, linie=True))
    cc.set_categories(kat_m)
    achsen(cc, None, "Watt")
    cc.x_axis.number_format = "HH:MM"
    cc.x_axis.tickLblSkip = 120
    cc.x_axis.tickMarkSkip = 60
    cc.width, cc.height = 21.5, 8.5
    u.add_chart(cc, "A%d" % (zeile_b + 18))

    u.sheet_view.zoomScale = 100
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    wb.save(ziel)
    return dict(N=N, tage=nt, monate=nm, n=n, cK=cK, cW=cW, cDt=cDt)


def main():
    ap = argparse.ArgumentParser(description="Strom-Excel bauen")
    ap.add_argument("--offline", action="store_true", help="nur lokale Kopie nutzen (kein Abruf vom Pi)")
    ap.add_argument("--testdaten", action="store_true", help="Beispieldaten aus testdaten/ nutzen")
    a = ap.parse_args()

    if a.testdaten:
        ordner, ziel = ORDNER_TEST, os.path.join(PROJEKT, "Stromverbrauch-TEST.xlsx")
    else:
        if not a.offline:
            vom_pi_holen()
        ordner, ziel = ORDNER_DATEN, os.path.join(PROJEKT, "Stromverbrauch.xlsx")

    zeilen = csv_lesen(ordner)
    if not zeilen:
        print("Keine Messwerte gefunden in %s. Läuft der Logger auf dem Pi?" % ordner)
        sys.exit(1)
    namen = geraete_reihenfolge(zeilen)
    try:
        info = excel_bauen(zeilen, namen, ziel)
    except PermissionError:
        print("Die Datei ist in Excel geöffnet. Bitte schließen und nochmal starten: %s" % ziel)
        sys.exit(1)
    print("Fertig: %s" % ziel)
    print("  %d Zeitpunkte, %d Tage, %d Monat(e), Geräte: %s" % (info["N"], info["tage"], info["monate"], ", ".join(namen)))


if __name__ == "__main__":
    main()
