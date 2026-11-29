#!/usr/bin/env python3
"""Strom-Logger: holt jede Minute die Werte der Steckdosen aus Home Assistant,
speichert sie als CSV (eine Monatsdatei) und zeigt ein Dashboard im Browser.
Nur Python-Standardbibliothek.

Webseiten (Port 8091):
  /                     Dashboard
  /api/jetzt            aktuelle Watt (live aus Home Assistant)
  /api/zusammenfassung  Verbrauch/Kosten heute, Monat, Tage, Monate, Kurve heute
  POST /api/preis       Strompreis speichern  {"preis": 0.30}
  /api/oled             Seiten für das OLED-Display (ESP8266); /api/oled-config (GET/POST) Einstellungen
  /daten/               CSV-Dateien (für die Excel-Auswertung am Mac)

Einstellungen (optional, per Umgebungsvariable, vor allem für Tests):
  STROMLOG_DIR       Arbeitsordner (Standard: ~/stromlog)
  STROMLOG_INTERVALL Sekunden zwischen Messungen (Standard: 60)
  STROMLOG_PORT      Port des Web-Servers (Standard: 8091)
"""
import csv
import glob
import http.server
import json
import math
import os
import re
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import date, datetime, timedelta

BASIS = os.environ.get("STROMLOG_DIR") or os.path.expanduser("~/stromlog")
DATEN = os.path.join(BASIS, "daten")
WEB = os.path.join(BASIS, "web")
LOGDATEI = os.path.join(BASIS, "stromlog.log")
EINSTELLUNGEN = os.path.join(BASIS, "einstellungen.json")
INTERVALL = int(os.environ.get("STROMLOG_INTERVALL", "60"))
PORT = int(os.environ.get("STROMLOG_PORT", "8091"))
# Mediensteuerung (Klang-App von receiver-eq) wird unter /medien/ durchgereicht
KLANG_URL = os.environ.get("STROMLOG_KLANG_URL", "http://127.0.0.1:8080").rstrip("/")
EIGENE_API = ("/api/balkon", "/api/jetzt", "/api/zusammenfassung", "/api/preis", "/api/protokoll", "/api/geraet",
             "/api/oled", "/api/oled-config")
LOG_MAX = 1_000_000  # ca. 1 MB
KOPF = ["zeit", "geraet", "watt", "volt", "ampere", "kwh_zaehler"]
HA_TIMEOUT = 10        # Sekunden Wartezeit auf Home Assistant
MAX_LUECKE_H = 5 / 60  # Ersatzrechnung Watt x Zeit höchstens 5 Minuten pro Lücke
FARBEN_STANDARD = {"3D Drucker": "#7E57C2", "Kühlschrank": "#29B6F6", "Kaffeemaschine": "#FF8A65"}
PALETTE = ["#66BB6A", "#FFCA28", "#EC407A", "#26A69A", "#8D6E63", "#AB47BC", "#5C6BC0"]


# ------------------------------------------------------------------ Hilfen
def log(text):
    """Kurze Zeile mit Zeitstempel ins Log; Datei wird auf ~1 MB begrenzt."""
    try:
        zeile = "%s %s\n" % (datetime.now().astimezone().isoformat(timespec="seconds"), text)
        if os.path.exists(LOGDATEI) and os.path.getsize(LOGDATEI) > LOG_MAX:
            with open(LOGDATEI, "rb") as f:
                f.seek(-LOG_MAX // 2, os.SEEK_END)
                rest = f.read()
            rest = rest[rest.find(b"\n") + 1:]
            with open(LOGDATEI, "wb") as f:
                f.write(rest)
        with open(LOGDATEI, "a", encoding="utf-8") as f:
            f.write(zeile)
    except OSError:
        pass  # Logfehler dürfen den Dienst nie stoppen


def env_lesen():
    werte = {}
    with open(os.path.join(BASIS, ".env"), encoding="utf-8") as f:
        for zeile in f:
            zeile = zeile.strip()
            if not zeile or zeile.startswith("#") or "=" not in zeile:
                continue
            k, v = zeile.split("=", 1)
            werte[k.strip()] = v.strip().strip('"').strip("'")
    return werte


def geraete_lesen():
    with open(os.path.join(BASIS, "geraete.json"), encoding="utf-8") as f:
        return json.load(f)["geraete"]


def farben(namen):
    out, i = {}, 0
    for n in namen:
        if n in FARBEN_STANDARD:
            out[n] = FARBEN_STANDARD[n]
        else:
            out[n] = PALETTE[i % len(PALETTE)]
            i += 1
    return out


def preis_lesen():
    try:
        with open(EINSTELLUNGEN, encoding="utf-8") as f:
            p = float(json.load(f).get("preis", 0.30))
            if 0 < p < 5:
                return p
    except (OSError, ValueError, TypeError):
        pass
    return 0.30


def preis_speichern(p):
    daten = {}
    try:
        with open(EINSTELLUNGEN, encoding="utf-8") as f:
            daten = json.load(f)
    except (OSError, ValueError):
        pass
    daten["preis"] = p
    tmp = EINSTELLUNGEN + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(daten, f)
    os.replace(tmp, EINSTELLUNGEN)


def token_verbergen(text):
    try:
        cfg = env_lesen()
    except Exception:
        cfg = {}
    for schluessel in ("HA_TOKEN", "IG_TOKEN"):
        tok = cfg.get(schluessel, "")
        if tok:
            text = text.replace(tok, "***")
    return text


# ------------------------------------------------------------------ Messen
def wert_holen(ha_url, token, entity):
    """Gibt float zurück oder None (nicht verfügbar/ungültig). HA-Verbindungsfehler -> Exception."""
    req = urllib.request.Request(
        "%s/api/states/%s" % (ha_url.rstrip("/"), entity),
        headers={"Authorization": "Bearer " + token},
    )
    try:
        with urllib.request.urlopen(req, timeout=HA_TIMEOUT) as r:
            state = json.load(r).get("state")
    except urllib.error.HTTPError as e:
        if e.code == 404:
            log("Entität nicht gefunden: %s" % entity)
            return None
        raise
    try:
        v = float(state)
    except (TypeError, ValueError):
        return None
    return v if math.isfinite(v) else None


def zahl(v, stellen=None):
    if v is None:
        return ""
    if stellen is not None:
        return "%.*f" % (stellen, v)
    return format(v, ".10g")


def _zahl_aus(state):
    try:
        v = float(state)
    except (TypeError, ValueError):
        return None
    return v if math.isfinite(v) else None


_buendel_ok = [True]   # merkt sich, ob die Sammelabfrage funktioniert


def werte_holen(ha_url, token, entities):
    """Holt viele Werte mit EINER Anfrage (HA-Vorlagen-API) – schont Home Assistant.
    Ergebnis: {entity: float|None}. Klappt die Sammelabfrage nicht, einzeln abfragen.
    Bei Zeitüberschreitung ein zweiter Versuch."""
    entities = list(dict.fromkeys(entities))
    if _buendel_ok[0]:
        vorlage = "{{ {%s} | tojson }}" % ", ".join('"%s": states("%s")' % (e, e) for e in entities)
        req = urllib.request.Request(
            "%s/api/template" % ha_url.rstrip("/"),
            data=json.dumps({"template": vorlage}).encode(),
            headers={"Authorization": "Bearer " + token, "Content-Type": "application/json"}, method="POST")
        for versuch in range(2):
            try:
                with urllib.request.urlopen(req, timeout=HA_TIMEOUT) as r:
                    roh = json.loads(r.read().decode("utf-8"))
                return {e: _zahl_aus(roh.get(e)) for e in entities}
            except urllib.error.HTTPError as e:
                if e.code in (400, 404, 405, 501):   # Vorlagen-API nicht nutzbar -> künftig einzeln
                    _buendel_ok[0] = False
                    log("Sammelabfrage nicht möglich (HTTP %d), frage einzeln ab" % e.code)
                    break
                raise
            except (urllib.error.URLError, TimeoutError, ConnectionError) as e:
                if versuch == 1:
                    raise
                time.sleep(1)
    return {e: wert_holen(ha_url, token, e) for e in entities}


def messen(ha_url, token, geraete, zeit):
    alle = [g[k] for g in geraete for k in ("watt", "volt", "strom_ma", "kwh")]
    werte = werte_holen(ha_url, token, alle)
    zeilen = []
    for g in geraete:
        w, u, ma, k = (werte.get(g[x]) for x in ("watt", "volt", "strom_ma", "kwh"))
        a = None if ma is None else ma / 1000.0
        if w is None and u is None and a is None and k is None:
            continue
        zeilen.append([zeit, g["name"], zahl(w), zahl(u), zahl(a, 3), zahl(k)])
    return zeilen


def speichern(zeilen, slot):
    os.makedirs(DATEN, exist_ok=True)
    pfad = os.path.join(DATEN, "strom-%s.csv" % datetime.fromtimestamp(slot).strftime("%Y-%m"))
    neu = not os.path.exists(pfad) or os.path.getsize(pfad) == 0
    with open(pfad, "a", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        if neu:
            w.writerow(KOPF)
        w.writerows(zeilen)


# ------------------------------------------------------------------ Auswertung
_cache_datei = {}   # pfad -> (mtime, size, ergebnis)
_cache_lock = threading.Lock()


def _f(s):
    try:
        return float(s) if s else None
    except ValueError:
        return None


AN_SCHWELLE_W = 2.0      # ab dieser Leistung gilt ein Gerät als "an"
STANDBY_MAX_W = 8.0      # Werte über 0 bis hierhin zählen als Standby


def datei_auswerten(pfad, e=None):
    """Wertet eine Monats-CSV aus; mit e (früheres Ergebnis) werden nur die neu angehängten Zeilen gelesen.
    Ergebnis je Datum/Gerät: kWh (tage), Max-Watt, 5-min-Kurve, Stundenmittel, Laufzeit/Einschaltvorgänge/Standby,
    Minutenwerte (nur gestern/heute), letzte Werte je Gerät, Zeilenzahl, Leseposition.
    kWh eines Intervalls = Zählerdifferenz zur nächsten Messung (dem Starttag zugeordnet);
    fehlt der Zähler oder fällt er, dann Watt x Zeit (höchstens 5 Minuten)."""
    if e is None:
        e = {"tage": {}, "max_w": {}, "kurve": {}, "stunde": {}, "info": {}, "minuten": {},
             "vorher": {}, "an_vorher": {}, "zuletzt": {}, "letzte": None, "zeilen": 0, "pos": 0}
    tage, max_w, kurve, vorher = e["tage"], e["max_w"], e["kurve"], e["vorher"]
    stunde, info, minuten, an_vorher, zuletzt = e["stunde"], e["info"], e["minuten"], e["an_vorher"], e["zuletzt"]
    letzte, n = e["letzte"], e["zeilen"]
    ab_minuten = (date.today() - timedelta(days=1)).isoformat()
    with open(pfad, "rb") as fh:
        fh.seek(e["pos"])
        roh = fh.read()
    ende = roh.rfind(b"\n") + 1          # nur vollständige Zeilen
    e["pos"] += ende
    zeilen = roh[:ende].decode("utf-8", "replace").splitlines()
    if zeilen and zeilen[0].startswith("zeit,"):
        zeilen = zeilen[1:]
    for z in csv.reader(zeilen):
        if len(z) < 6:
            continue
        try:
            t = datetime.fromisoformat(z[0])
        except ValueError:
            continue
        n += 1
        g, w, k = z[1], _f(z[2]), _f(z[5])
        d = z[0][:10]
        ep = t.timestamp()
        letzte = z[0]
        zuletzt[g] = (z[0], w, _f(z[3]), _f(z[4]), k)
        if w is not None:
            mw = max_w.setdefault(d, {})
            inf = info.setdefault(d, {}).setdefault(g, {"an_min": 0, "einschalt": 0, "max_w": 0.0, "max_zeit": None,
                                                         "summe_w": 0.0, "anzahl": 0, "standby_s": 0.0, "standby_n": 0})
            if w > mw.get(g, 0):
                mw[g] = w
            if w > inf["max_w"]:
                inf["max_w"], inf["max_zeit"] = w, z[0][11:16]
            inf["summe_w"] += w
            inf["anzahl"] += 1
            an = w > AN_SCHWELLE_W
            if an:
                inf["an_min"] += 1
                if not an_vorher.get(g, False):
                    inf["einschalt"] += 1
            elif w > 0 and w <= STANDBY_MAX_W:
                inf["standby_s"] += w
                inf["standby_n"] += 1
            an_vorher[g] = an
            slot = (t.hour * 60 + t.minute) // 5
            kd = kurve.setdefault(d, {}).setdefault(g, {})
            s_, c_ = kd.get(slot, (0.0, 0))
            kd[slot] = (s_ + w, c_ + 1)
            sd = stunde.setdefault(d, {}).setdefault(g, {})
            s_, c_ = sd.get(t.hour, (0.0, 0))
            sd[t.hour] = (s_ + w, c_ + 1)
            if d >= ab_minuten:
                minuten.setdefault(d, {}).setdefault(g, {})[t.hour * 60 + t.minute] = w
        v = vorher.get(g)
        if v is not None:
            ep0, d0, k0, w0 = v
            if k is not None and k0 is not None and k >= k0:
                energie = k - k0
            else:
                energie = (w0 or 0) / 1000.0 * min((ep - ep0) / 3600.0, MAX_LUECKE_H)
            td = tage.setdefault(d0, {})
            td[g] = td.get(g, 0.0) + energie
        vorher[g] = (ep, d, k, w)
    for alt in [x for x in minuten if x < ab_minuten]:  # Minutenwerte nur für gestern/heute behalten
        del minuten[alt]
    e["letzte"], e["zeilen"] = letzte, n
    return e


def datei_cache(pfad):
    """Ergebnis je Datei merken; wächst die Datei nur, werden nur die neuen Zeilen gelesen."""
    with _cache_lock:
        st = os.stat(pfad)
        c = _cache_datei.get(pfad)
        if c and c[0] == st.st_size:
            return c[1]
        alt = c[1] if c and st.st_size > c[0] and c[1]["pos"] <= st.st_size else None
        erg = datei_auswerten(pfad, alt)
        _cache_datei[pfad] = (st.st_size, erg)
        return erg


def zusammenfassung():
    namen = [g["name"] for g in geraete_lesen()]
    preis = preis_lesen()
    dateien = sorted(glob.glob(os.path.join(DATEN, "strom-*.csv")))
    tage, max_w, kurve = {}, {}, {}
    letzte, zeilen = None, 0
    for p in dateien:
        e = datei_cache(p)
        for d, werte in e["tage"].items():
            ziel = tage.setdefault(d, {})
            for g, v in werte.items():
                ziel[g] = ziel.get(g, 0.0) + v
        max_w.update(e["max_w"])
        kurve.update(e["kurve"])
        zeilen += e["zeilen"]
        if e["letzte"] and (letzte is None or e["letzte"] > letzte):
            letzte = e["letzte"]
    for d in tage:  # Geräte, die nur in den Daten vorkommen, auch zeigen
        for g in tage[d]:
            if g not in namen:
                namen.append(g)

    heute = date.today().isoformat()
    monat = heute[:7]

    def summe(dlist):
        out = {g: 0.0 for g in namen}
        for d in dlist:
            for g, v in tage.get(d, {}).items():
                out[g] = out.get(g, 0.0) + v
        return out

    monat_tage = sorted(d for d in tage if d.startswith(monat))
    heute_kwh = summe([heute])
    monat_kwh = summe(monat_tage)
    # Hochrechnung: Durchschnitt der letzten bis zu 30 vollen Tage x 365 (ohne vollen Tag: heute)
    volle = sorted(d for d in tage if d < heute)[-30:]
    basis = volle or ([heute] if heute in tage else [])
    schnitt = sum(sum(tage[d].values()) for d in basis) / len(basis) if basis else 0.0

    letzte30 = [(date.today() - timedelta(days=i)).isoformat() for i in range(29, -1, -1)]
    tage_liste = [{"datum": d, "kwh": {g: round(tage.get(d, {}).get(g, 0.0), 4) for g in namen}} for d in letzte30]

    monate = {}
    for d, werte in tage.items():
        m = monate.setdefault(d[:7], {g: 0.0 for g in namen})
        for g, v in werte.items():
            m[g] = m.get(g, 0.0) + v
    monate_liste = [{"monat": m, "kwh": {g: round(v, 4) for g, v in monate[m].items()}} for m in sorted(monate)]

    kurve_heute = {}
    for g in namen:
        slots = kurve.get(heute, {}).get(g, {})
        kurve_heute[g] = [round(slots[s][0] / slots[s][1], 1) if s in slots else None for s in range(288)]

    return {
        "geraete": namen,
        "farben": farben(namen),
        "preis": preis,
        "heute": heute,
        "heute_kwh": {g: round(v, 4) for g, v in heute_kwh.items()},
        "monat": monat,
        "monat_kwh": {g: round(v, 4) for g, v in monat_kwh.items()},
        "monat_tage_mit_daten": len(monat_tage),
        "schnitt_kwh_pro_tag": round(schnitt, 4),
        "schnitt_basis_tage": len(basis),
        "max_w_heute": max_w.get(heute, {}),
        "tage": tage_liste,
        "monate": monate_liste,
        "kurve_heute": kurve_heute,
        "letzte_messung": letzte,
        "zeilen": zeilen,
    }


def geraet_detail(name):
    """Alle Kennzahlen und Verläufe für ein einzelnes Gerät."""
    namen = [g["name"] for g in geraete_lesen()]
    preis = preis_lesen()
    dateien = sorted(glob.glob(os.path.join(DATEN, "strom-*.csv")))
    tage, info, stunde, minuten, zuletzt = {}, {}, {}, {}, None
    for p in dateien:
        e = datei_cache(p)
        for d, werte in e["tage"].items():
            if name in werte:
                tage[d] = tage.get(d, 0.0) + werte[name]
        for quelle, ziel in ((e["info"], info), (e["stunde"], stunde), (e["minuten"], minuten)):
            for d, werte in quelle.items():
                if name in werte:
                    ziel[d] = werte[name]
        z = e["zuletzt"].get(name)
        if z and (zuletzt is None or z[0] > zuletzt[0]):
            zuletzt = z
    if name not in namen and not tage:
        return None
    heute = date.today()
    h = heute.isoformat()
    monat = h[:7]
    inf = info.get(h, {})
    anzahl = inf.get("anzahl", 0)
    letzte30 = [(heute - timedelta(days=i)).isoformat() for i in range(29, -1, -1)]
    letzte7 = [(heute - timedelta(days=i)).isoformat() for i in range(6, -1, -1)]
    # typischer Tag: Mittel je Stunde über die letzten 30 Tage
    profil = []
    for std in range(24):
        sm = sum(stunde.get(d, {}).get(std, (0, 0))[0] for d in letzte30)
        cn = sum(stunde.get(d, {}).get(std, (0, 0))[1] for d in letzte30)
        profil.append(round(sm / cn, 1) if cn else None)
    woche = []
    for d in letzte7:
        for std in range(24):
            sc = stunde.get(d, {}).get(std)
            woche.append(round(sc[0] / sc[1], 1) if sc and sc[1] else None)
    mins = minuten.get(h, {})
    sb_n = sum(info.get(d, {}).get("standby_n", 0) for d in letzte30)
    sb_s = sum(info.get(d, {}).get("standby_s", 0.0) for d in letzte30)
    volle = sorted(d for d in tage if d < h)[-30:]
    schnitt = sum(tage[d] for d in volle) / len(volle) if volle else tage.get(h, 0.0)
    return {
        "name": name,
        "farbe": farben(namen if name in namen else namen + [name])[name],
        "preis": preis,
        "heute": h,
        "heute_kwh": round(tage.get(h, 0.0), 4),
        "monat_kwh": round(sum(v for d, v in tage.items() if d.startswith(monat)), 4),
        "schnitt_kwh_pro_tag": round(schnitt, 4),
        "an_min_heute": inf.get("an_min", 0),
        "einschalt_heute": inf.get("einschalt", 0),
        "max_w_heute": inf.get("max_w"),
        "max_zeit_heute": inf.get("max_zeit"),
        "mittel_w_heute": round(inf["summe_w"] / anzahl, 1) if anzahl else None,
        "standby_w": round(sb_s / sb_n, 2) if sb_n else None,
        "zuletzt": {"zeit": zuletzt[0], "watt": zuletzt[1], "volt": zuletzt[2], "ampere": zuletzt[3],
                    "zaehler_kwh": zuletzt[4]} if zuletzt else None,
        "minuten_heute": [mins.get(m) for m in range(1440)],
        "woche_tage": letzte7,
        "woche_stunden": woche,
        "tage": [{"datum": d, "kwh": round(tage.get(d, 0.0), 4),
                  "an_h": round(info.get(d, {}).get("an_min", 0) / 60, 2)} for d in letzte30],
        "profil": profil,
    }


# ------------------------------------------------------------------ Live-Werte
_jetzt_cache = {"zeit": 0.0, "daten": None}
_jetzt_lock = threading.Lock()


def letzte_csv_werte():
    dateien = sorted(glob.glob(os.path.join(DATEN, "strom-*.csv")))
    if not dateien:
        return None, {}
    werte, zeit = {}, None
    with open(dateien[-1], "rb") as f:
        f.seek(0, os.SEEK_END)
        f.seek(max(0, f.tell() - 4096))
        zeilen = f.read().decode("utf-8", "replace").splitlines()[1:]
    for z in csv.reader(zeilen):
        if len(z) >= 3 and z[0][:2] == "20":
            zeit = z[0]
            werte[z[1]] = _f(z[2])
    return zeit, werte


def _grund(e):
    """Kurze, verständliche Fehlerbeschreibung (ohne Token)."""
    t = token_verbergen(str(e))
    if isinstance(e, urllib.error.HTTPError):
        return "Home Assistant meldet Fehler %d" % e.code
    if "timed out" in t or isinstance(e, TimeoutError):
        return "Home Assistant hat nicht rechtzeitig geantwortet"
    if "refused" in t.lower():
        return "Home Assistant nicht erreichbar (Verbindung abgelehnt)"
    return "Home Assistant nicht erreichbar (%s)" % t[:80]


def jetzt():
    with _jetzt_lock:
        if _jetzt_cache["daten"] and time.time() - _jetzt_cache["zeit"] < 3:
            return _jetzt_cache["daten"]
    geraete = geraete_lesen()
    fehler = None
    for versuch in range(1):  # werte_holen versucht es selbst zweimal
        try:
            cfg = env_lesen()
            w = werte_holen(cfg["HA_URL"], cfg["HA_TOKEN"], [g["watt"] for g in geraete])
            watt = {g["name"]: w.get(g["watt"]) for g in geraete}
            daten = {"quelle": "live", "zeit": datetime.now().astimezone().isoformat(timespec="seconds"), "watt": watt}
            break
        except Exception as e:
            fehler = e
            time.sleep(0.5)
    else:
        grund = _grund(fehler)
        log("Live-Abfrage fehlgeschlagen: %s" % grund)
        zeit, watt = letzte_csv_werte()
        daten = {"quelle": "csv", "zeit": zeit, "watt": watt, "grund": grund}
    with _jetzt_lock:
        _jetzt_cache.update(zeit=time.time(), daten=daten)
    return daten


def protokoll(n=40):
    """Letzte Zeilen des Logs (enthält nie das Token)."""
    try:
        with open(LOGDATEI, "rb") as f:
            f.seek(0, os.SEEK_END)
            f.seek(max(0, f.tell() - 16000))
            zeilen = f.read().decode("utf-8", "replace").splitlines()[1:]
        return token_verbergen("\n".join(zeilen[-n:]))
    except OSError:
        return "(noch kein Protokoll)"


# ------------------------------------------------------------------ Web-Server
CSV_NAME = re.compile(r"^(strom|balkon)-\d{4}-\d{2}\.csv$")
STATISCH = {"/": ("index.html", "text/html; charset=utf-8"),
            "/index.html": ("index.html", "text/html; charset=utf-8"),
            "/icon.png": ("icon.png", "image/png"),
            "/manifest.json": ("manifest.json", "application/manifest+json")}


class Handler(http.server.BaseHTTPRequestHandler):
    server_version = "stromlog"

    def log_message(self, *args):
        pass

    def senden(self, code, inhalt, typ, cache=False):
        if isinstance(inhalt, str):
            inhalt = inhalt.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", typ)
        self.send_header("Content-Length", str(len(inhalt)))
        self.send_header("Cache-Control", "max-age=300" if cache else "no-store")
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(inhalt)

    def json_senden(self, obj, code=200):
        self.senden(code, json.dumps(obj, ensure_ascii=False), "application/json; charset=utf-8")

    def nicht_gefunden(self):
        self.senden(404, "Nicht gefunden", "text/plain; charset=utf-8")

    def datei_senden(self, ordner, name, typ, cache=False):
        pfad = os.path.join(ordner, name)
        if os.path.dirname(os.path.realpath(pfad)) != os.path.realpath(ordner) or not os.path.isfile(pfad):
            return self.nicht_gefunden()
        with open(pfad, "rb") as f:
            self.senden(200, f.read(), typ, cache)

    def weiterreichen(self, ziel_pfad, body=None):
        """Reicht eine Anfrage an die Klang-App (receiver-eq) weiter und gibt deren Antwort zurück."""
        kopf = {"Content-Type": self.headers.get("Content-Type", "application/json")} if body is not None else {}
        req = urllib.request.Request(KLANG_URL + ziel_pfad, data=body, headers=kopf,
                                     method="POST" if body is not None else "GET")
        try:
            with urllib.request.urlopen(req, timeout=15) as r:
                return self.senden(r.status, r.read(), r.headers.get("Content-Type", "application/octet-stream"))
        except urllib.error.HTTPError as e:
            return self.senden(e.code, e.read(), e.headers.get("Content-Type", "application/json"))
        except Exception:
            return self.senden(502, '{"error":"Mediensteuerung (receiver-eq) nicht erreichbar"}',
                               "application/json; charset=utf-8")

    def daten_liste(self):
        namen = sorted(n for n in os.listdir(DATEN) if CSV_NAME.match(n)) if os.path.isdir(DATEN) else []
        html = ("<!DOCTYPE html><html><head><meta charset=utf-8><title>Daten</title></head><body><ul>\n%s\n"
                "</ul></body></html>") % "\n".join('<li><a href="%s">%s</a></li>' % (n, n) for n in namen)
        self.senden(200, html, "text/html; charset=utf-8")

    def do_GET(self):
        pfad = urllib.parse.urlsplit(self.path).path
        try:
            if pfad in STATISCH:
                name, typ = STATISCH[pfad]
                return self.datei_senden(WEB, name, typ, cache=(name != "index.html"))
            if pfad == "/api/jetzt":
                return self.json_senden(jetzt())
            if pfad == "/api/balkon":
                return self.json_senden(balkon_auswerten())
            if pfad == "/api/zusammenfassung":
                return self.json_senden(zusammenfassung())
            if pfad == "/api/geraet":
                q = urllib.parse.parse_qs(urllib.parse.urlsplit(self.path).query)
                daten = geraet_detail((q.get("name") or [""])[0])
                return self.json_senden(daten) if daten else self.json_senden({"fehler": "Gerät unbekannt"}, 404)
            if pfad == "/api/oled":
                return self.json_senden(oled_antwort())
            if pfad == "/api/oled-config":
                return self.json_senden(oled_config_lesen())
            if pfad == "/api/protokoll":
                return self.senden(200, protokoll(), "text/plain; charset=utf-8")
            if pfad in ("/daten", "/daten/"):
                return self.daten_liste()
            if pfad in ("/medien", "/medien/"):
                return self.weiterreichen("/")
            if pfad.startswith("/api/") and pfad not in EIGENE_API:
                return self.weiterreichen(pfad)
            # CSV-Dateien: /daten/strom-YYYY-MM.csv (und alte Adresse /strom-YYYY-MM.csv)
            name = pfad[len("/daten/"):] if pfad.startswith("/daten/") else pfad.lstrip("/")
            if CSV_NAME.match(name):
                return self.datei_senden(DATEN, name, "text/csv; charset=utf-8")
            return self.nicht_gefunden()
        except Exception as e:
            log("Web-Fehler bei %s: %s" % (pfad, token_verbergen(str(e))))
            return self.senden(500, "Fehler", "text/plain; charset=utf-8")

    do_HEAD = do_GET

    def do_POST(self):
        pfad = urllib.parse.urlsplit(self.path).path
        if pfad.startswith("/api/") and pfad not in EIGENE_API:
            laenge = int(self.headers.get("Content-Length", "0") or 0)
            if laenge > 20000:
                return self.senden(413, "Zu groß", "text/plain; charset=utf-8")
            return self.weiterreichen(pfad, self.rfile.read(laenge))
        if pfad == "/api/oled-config":
            try:
                laenge = int(self.headers.get("Content-Length", "0") or 0)
            except ValueError:
                laenge = -1
            if laenge < 0 or laenge > OLED_MAX_BYTES:
                return self.json_senden({"ok": False, "fehler": "Anfrage zu groß (höchstens 5 KB)"}, 413)
            try:
                obj = json.loads(self.rfile.read(laenge).decode("utf-8") or "null")
            except (ValueError, UnicodeDecodeError):
                return self.json_senden({"ok": False, "fehler": "Kein gültiges JSON"}, 400)
            cfg, fehler = oled_config_pruefen(obj, oled_config_lesen())
            if fehler:
                return self.json_senden({"ok": False, "fehler": fehler}, 400)
            try:
                oled_config_speichern(cfg)
            except OSError as e:
                log("OLED-Konfiguration nicht gespeichert: %s" % e)
                return self.json_senden({"ok": False, "fehler": "Speichern fehlgeschlagen"}, 500)
            return self.json_senden({"ok": True, "config": cfg})
        if pfad != "/api/preis":
            return self.senden(405, "Nur lesen", "text/plain; charset=utf-8")
        try:
            laenge = int(self.headers.get("Content-Length", "0"))
            if laenge > 1000:
                raise ValueError("zu groß")
            p = float(json.loads(self.rfile.read(laenge) or b"{}").get("preis"))
            if not math.isfinite(p) or not (0 < p < 5):
                raise ValueError("außerhalb 0-5")
        except (ValueError, TypeError, AttributeError):
            return self.json_senden({"ok": False, "fehler": "Preis muss eine Zahl zwischen 0 und 5 sein"}, 400)
        preis_speichern(round(p, 4))
        return self.json_senden({"ok": True, "preis": round(p, 4)})

    def _verboten(self):
        self.senden(405, "Nur lesen", "text/plain; charset=utf-8")

    do_PUT = do_DELETE = do_PATCH = do_OPTIONS = _verboten


def server_starten():
    os.makedirs(DATEN, exist_ok=True)
    srv = http.server.ThreadingHTTPServer(("0.0.0.0", PORT), Handler)
    srv.daemon_threads = True
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    log("Web-Server läuft auf Port %d" % PORT)
    return srv


# ------------------------------------------------------------------ Balkon-Thermometer
BALKON_KOPF = ["zeit", "temperatur", "luftfeuchte", "batterie"]
BALKON_SLOT = 300   # alle 5 Minuten ein Wert


def balkon_entities():
    try:
        with open(os.path.join(BASIS, "geraete.json"), encoding="utf-8") as f:
            b = json.load(f).get("balkon")
    except (OSError, ValueError):
        return None
    return b if b and all(k in b for k in ("temp", "feuchte", "batterie")) else None


def balkon_speichern(zeilen):
    """zeilen: [(datetime, temp, feuchte, batterie)] nach Monat getrennt anhängen."""
    os.makedirs(DATEN, exist_ok=True)
    for z in zeilen:
        pfad = os.path.join(DATEN, "balkon-%s.csv" % z[0].strftime("%Y-%m"))
        neu = not os.path.exists(pfad) or os.path.getsize(pfad) == 0
        with open(pfad, "a", encoding="utf-8", newline="") as f:
            w = csv.writer(f)
            if neu:
                w.writerow(BALKON_KOPF)
            w.writerow([z[0].astimezone().isoformat(timespec="seconds")] + [zahl(v) for v in z[1:]])


def balkon_messen(cfg, slot):
    b = balkon_entities()
    if not b:
        return
    w = werte_holen(cfg["HA_URL"], cfg["HA_TOKEN"], [b["temp"], b["feuchte"], b["batterie"]])
    t, f, bat = w.get(b["temp"]), w.get(b["feuchte"]), w.get(b["batterie"])
    if t is None and f is None:
        return
    balkon_speichern([(datetime.fromtimestamp(slot), t, f, bat)])


def balkon_nachtragen():
    """Beim ersten Start: die letzten Tage aus dem Verlauf von Home Assistant übernehmen (5-Minuten-Raster)."""
    b = balkon_entities()
    marke = os.path.join(BASIS, "balkon_nachgetragen")
    if not b or os.path.exists(marke):
        return
    try:
        cfg = env_lesen()
        start = (datetime.now().astimezone() - timedelta(days=9)).isoformat(timespec="seconds")
        ids = [b["temp"], b["feuchte"], b["batterie"]]
        ende = datetime.now().astimezone().isoformat(timespec="seconds")
        url = "%s/api/history/period/%s?end_time=%s&filter_entity_id=%s&minimal_response&no_attributes" % (
            cfg["HA_URL"].rstrip("/"), urllib.parse.quote(start), urllib.parse.quote(ende), ",".join(ids))
        req = urllib.request.Request(url, headers={"Authorization": "Bearer " + cfg["HA_TOKEN"]})
        with urllib.request.urlopen(req, timeout=60) as r:
            verlauf = json.load(r)
        ereignisse = []   # (epoch, index, wert)
        for liste in verlauf:
            for e in liste:
                eid = e.get("entity_id") or liste[0].get("entity_id")
                if eid not in ids:
                    continue
                v = _zahl_aus(e.get("state"))
                ts = e.get("last_changed") or e.get("last_updated")
                if v is None or not ts:
                    continue
                ereignisse.append((datetime.fromisoformat(ts).timestamp(), ids.index(eid), v))
        if not ereignisse:
            log("Balkon: Verlauf von Home Assistant war leer")
            return
        ereignisse.sort()
        vorhanden = balkon_lesen()
        bis = vorhanden[0][0] if vorhanden else float("inf")   # nur Lücken vor den eigenen Messungen füllen
        aktuell = [None, None, None]
        zeilen, i = [], 0
        slot = int(ereignisse[0][0] // BALKON_SLOT) * BALKON_SLOT
        ende = int(time.time() // BALKON_SLOT) * BALKON_SLOT
        while slot <= ende:
            while i < len(ereignisse) and ereignisse[i][0] <= slot + BALKON_SLOT:
                aktuell[ereignisse[i][1]] = ereignisse[i][2]
                i += 1
            if (aktuell[0] is not None or aktuell[1] is not None) and slot + BALKON_SLOT < bis:
                zeilen.append((datetime.fromtimestamp(slot + BALKON_SLOT), *aktuell))
            slot += BALKON_SLOT
        balkon_speichern(zeilen)
        open(marke, "w").close()
        log("Balkon: %d Werte aus dem Verlauf von Home Assistant übernommen" % len(zeilen))
    except Exception as e:
        log("Balkon-Nachtragen fehlgeschlagen: %s: %s" % (type(e).__name__, token_verbergen(str(e))))


def balkon_lesen():
    """Alle Messungen als sortierte Liste (epoch, temp, feuchte, batterie)."""
    zeilen = []
    for pfad in sorted(glob.glob(os.path.join(DATEN, "balkon-*.csv"))):
        try:
            with open(pfad, encoding="utf-8", newline="") as f:
                for z in csv.DictReader(f):
                    try:
                        ts = datetime.fromisoformat(z["zeit"]).timestamp()
                    except (ValueError, KeyError, TypeError):
                        continue
                    zeilen.append((ts, _zahl_aus(z.get("temperatur")), _zahl_aus(z.get("luftfeuchte")), _zahl_aus(z.get("batterie"))))
        except OSError:
            continue
    zeilen.sort(key=lambda r: r[0])
    b = balkon_entities() or {}
    try:   # "ab" in geraete.json: frühere Werte ignorieren (z. B. Sensor lag noch drinnen)
        ab = datetime.fromisoformat(b["ab"]).timestamp() if b.get("ab") else None
    except ValueError:
        ab = None
    return [r for r in zeilen if ab is None or r[0] >= ab]


def _gruppen(zeilen, idx, schluessel):
    """Gruppiert nach schluessel(datetime) -> [(schluessel, min, mittel, max)] in zeitlicher Reihenfolge."""
    g = {}
    for r in zeilen:
        if r[idx] is None:
            continue
        g.setdefault(schluessel(datetime.fromtimestamp(r[0])), []).append(r[idx])
    return [[k, round(min(v), 1), round(sum(v) / len(v), 1), round(max(v), 1)] for k, v in g.items()]


def balkon_auswerten():
    zeilen = balkon_lesen()
    jetzt_ts = time.time()
    if not zeilen:
        return {"leer": True}
    letzte = zeilen[-1]

    def extrem(idx, sekunden):
        w = [(r[idx], r[0]) for r in zeilen if r[idx] is not None and (sekunden is None or r[0] >= jetzt_ts - sekunden)]
        if not w:
            return None
        lo, hi = min(w), max(w)
        return {"min": lo[0], "min_zeit": lo[1], "max": hi[0], "max_zeit": hi[1],
                "mittel": round(sum(x[0] for x in w) / len(w), 1)}

    def bereich(idx, sekunden, schluessel):
        return _gruppen([r for r in zeilen if r[0] >= jetzt_ts - sekunden], idx, schluessel)

    stunde = lambda d: d.strftime("%Y-%m-%dT%H:00")
    viertel = lambda d: d.strftime("%Y-%m-%dT%H:") + "%02d" % (d.minute // 15 * 15)
    tag = lambda d: d.strftime("%Y-%m-%d")
    monat = lambda d: d.strftime("%Y-%m")
    out = {"leer": False, "stand": letzte[0], "erste": zeilen[0][0], "anzahl": len(zeilen),
           "aktuell": {"temp": letzte[1], "feuchte": letzte[2], "batterie": letzte[3]}}
    for name, idx in (("temp", 1), ("feuchte", 2)):
        out[name] = {
            "kennzahlen": {"h24": extrem(idx, 86400), "d7": extrem(idx, 7 * 86400),
                           "d30": extrem(idx, 30 * 86400), "alle": extrem(idx, None)},
            "tag": bereich(idx, 86400, viertel),
            "woche": bereich(idx, 7 * 86400, stunde),
            "monat": bereich(idx, 31 * 86400, tag),
            "jahr": bereich(idx, 366 * 86400, monat),
        }
    return out


# ------------------------------------------------------------------ OLED-Display (ESP8266)
# Schnittstelle: Der ESP holt /api/oled und zeigt die Seiten an.
OLED_DATEI = os.path.join(BASIS, "oled.json")
INSTA_DATEI = os.path.join(BASIS, "insta.json")
OLED_IDS = ("strom", "song", "balkon", "insta", "uhr")
OLED_MAX_BYTES = 5120
OLED_WARTEN = 0.7            # so lange wartet /api/oled höchstens auf langsame Quellen (Sekunden)
SONG_TIMEOUT = 2             # Sekunden Wartezeit auf die Klang-App (läuft im Hintergrund)
INSTA_INTERVALL = 30 * 60    # Meta sperrt bei zu vielen Abfragen: höchstens alle 30 Minuten
INSTA_WIEDER = 10 * 60       # nach einem Fehler frühestens nach 10 Minuten erneut
INSTA_USER_STANDARD = ""   # IG_USER_ID in .env setzen
INSTA_API = "https://graph.facebook.com/v23.0/"
WOCHENTAGE = ("Mo", "Di", "Mi", "Do", "Fr", "Sa", "So")
ZEIT_HHMM = re.compile(r"^([01]\d|2[0-3]):[0-5]\d$")
OLED_STANDARD = {
    "seiten": [{"id": i, "an": i != "uhr"} for i in OLED_IDS],
    "dauer": 8, "abfrage": 10, "helligkeit": 180,
    "nacht_an": False, "nacht_von": "23:00", "nacht_bis": "07:00",
    "song_nur_wenn_spielt": True,
}
_oled_lock = threading.Lock()
_insta_lock = threading.Lock()
_hg = {}                     # Hintergrund-Zwischenspeicher: name -> {wert, zeit, ok, thread}
_hg_lock = threading.Lock()


def _hg_start(name, fn, max_alter):
    """Startet fn im Hintergrund, wenn der Wert älter als max_alter ist und nicht schon eine Abfrage läuft."""
    with _hg_lock:
        e = _hg.setdefault(name, {"wert": None, "zeit": 0.0, "ok": False, "thread": None})
        if time.time() - e["zeit"] < max_alter or (e["thread"] and e["thread"].is_alive()):
            return

        def arbeit():
            try:
                wert, ok = fn(), True
            except Exception as ex:
                wert, ok = e["wert"], False
                log("OLED-Quelle %s: %s: %s" % (name, type(ex).__name__, token_verbergen(str(ex))[:120]))
            with _hg_lock:
                e.update(wert=wert, zeit=time.time(), ok=ok)

        e["thread"] = threading.Thread(target=arbeit, daemon=True)
        e["thread"].start()


def _hg_lesen(name, bis):
    """(wert, ok): wartet höchstens bis zum Zeitpunkt `bis` (time.monotonic) auf eine laufende Abfrage."""
    with _hg_lock:
        e = _hg.get(name)
        t = e["thread"] if e else None
    if t and t.is_alive() and (e["wert"] is None):
        t.join(max(0.0, bis - time.monotonic()))
    with _hg_lock:
        return (e["wert"], e["ok"]) if e else (None, False)


def zahl_de(v, stellen=0):
    """Deutsch formatiert: Komma als Dezimalzeichen, Punkt als Tausendertrenner."""
    s = "{:,.{}f}".format(v, stellen)
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def kuerzen(text, n):
    text = str(text or "")
    return text if len(text) <= n else text[:n - 1].rstrip() + "."


def oled_config_pruefen(obj, aktuell):
    """Prüft eine Konfiguration. Gibt (config, None) oder (None, Fehlertext) zurück."""
    if not isinstance(obj, dict):
        return None, "Konfiguration muss ein Objekt sein"
    cfg = json.loads(json.dumps(aktuell))
    if "seiten" in obj:
        s = obj["seiten"]
        if not isinstance(s, list) or len(s) > len(OLED_IDS):
            return None, "seiten muss eine Liste mit höchstens %d Einträgen sein" % len(OLED_IDS)
        neu, gesehen = [], set()
        for x in s:
            if not isinstance(x, dict) or x.get("id") not in OLED_IDS:
                return None, "Unbekannte Seite (erlaubt: %s)" % ", ".join(OLED_IDS)
            if x["id"] in gesehen:
                return None, "Seite %s doppelt" % x["id"]
            if not isinstance(x.get("an"), bool):
                return None, "an muss true oder false sein (%s)" % x["id"]
            gesehen.add(x["id"])
            neu.append({"id": x["id"], "an": x["an"]})
        neu += [{"id": i, "an": False} for i in OLED_IDS if i not in gesehen]
        cfg["seiten"] = neu
    for k, lo, hi in (("dauer", 3, 60), ("abfrage", 5, 60), ("helligkeit", 0, 255)):
        if k in obj:
            v = obj[k]
            if isinstance(v, float) and math.isfinite(v) and v == int(v):
                v = int(v)
            if isinstance(v, bool) or not isinstance(v, int) or not lo <= v <= hi:
                return None, "%s muss eine ganze Zahl von %d bis %d sein" % (k, lo, hi)
            cfg[k] = v
    for k in ("nacht_an", "song_nur_wenn_spielt"):
        if k in obj:
            if not isinstance(obj[k], bool):
                return None, "%s muss true oder false sein" % k
            cfg[k] = obj[k]
    for k in ("nacht_von", "nacht_bis"):
        if k in obj:
            if not isinstance(obj[k], str) or not ZEIT_HHMM.match(obj[k]):
                return None, "%s muss eine Uhrzeit HH:MM sein" % k
            cfg[k] = obj[k]
    return cfg, None


def oled_config_lesen():
    """Gespeicherte Konfiguration, mit Standardwerten ergänzt (kaputte Datei -> Standard)."""
    try:
        with open(OLED_DATEI, encoding="utf-8") as f:
            roh = json.load(f)
        cfg, fehler = oled_config_pruefen(roh, OLED_STANDARD)
        if cfg:
            return cfg
    except (OSError, ValueError):
        pass
    return json.loads(json.dumps(OLED_STANDARD))


def oled_config_speichern(cfg):
    with _oled_lock:
        tmp = OLED_DATEI + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
        os.replace(tmp, OLED_DATEI)


def nacht_aktiv(cfg, jetzt_zeit=None):
    """True, wenn der Nachtmodus gerade das Display ausschalten soll (auch über Mitternacht)."""
    if not cfg["nacht_an"]:
        return False
    t = (jetzt_zeit or datetime.now()).strftime("%H:%M")
    von, bis = cfg["nacht_von"], cfg["nacht_bis"]
    if von == bis:
        return False
    return von <= t < bis if von < bis else (t >= von or t < bis)


# --- Instagram (Follower, höchstens alle 30 Minuten, Abruf im Hintergrund)
def insta_lesen():
    try:
        with open(INSTA_DATEI, encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, dict) else {}
    except (OSError, ValueError):
        return {}


def insta_speichern(d):
    tmp = INSTA_DATEI + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(d, f)
    os.replace(tmp, INSTA_DATEI)


def insta_token():
    try:
        return env_lesen().get("IG_TOKEN", "")
    except Exception:
        return ""


def insta_abrufen():
    """Eine Abfrage bei Meta; schreibt das Ergebnis in insta.json. Token nur im Header, nie im Log."""
    cfg = env_lesen()
    token, uid = cfg.get("IG_TOKEN", ""), cfg.get("IG_USER_ID") or INSTA_USER_STANDARD
    jetzt_ts = time.time()
    d = insta_lesen()
    d["versuch"] = jetzt_ts
    try:
        req = urllib.request.Request("%s%s?fields=followers_count" % (INSTA_API, urllib.parse.quote(uid, safe="")),
                                     headers={"Authorization": "Bearer " + token})
        with urllib.request.urlopen(req, timeout=15) as r:
            anzahl = int(json.load(r)["followers_count"])
        heute = date.today().isoformat()
        if d.get("tag") != heute or not isinstance(d.get("basis"), int):
            d["tag"], d["basis"] = heute, anzahl      # erster Wert des Tages
        d.update(follower=anzahl, zeit=jetzt_ts, fehler=None)
    except urllib.error.HTTPError as e:
        d["fehler"] = "Instagram meldet Fehler %d" % e.code
    except Exception as e:
        d["fehler"] = "Instagram nicht erreichbar (%s)" % type(e).__name__
    with _insta_lock:
        insta_speichern(d)
    if d.get("fehler"):
        log("Insta: %s" % token_verbergen(d["fehler"]))


def insta_anstossen():
    """Startet bei Bedarf (Token da, letzter Abruf lange her) einen Abruf im Hintergrund."""
    if not insta_token():
        return
    d = insta_lesen()
    faellig = INSTA_INTERVALL if not d.get("fehler") else INSTA_WIEDER
    if time.time() - max(d.get("versuch") or 0, 0) < faellig:
        return
    _hg_start("insta", insta_abrufen, faellig)


# --- Seiten
def seite_strom(daten, ok, kwh_heute):
    watt = (daten or {}).get("watt") or {}
    live = ok and (daten or {}).get("quelle") == "live"
    werte = sorted(((n, w) for n, w in watt.items() if w is not None), key=lambda x: -x[1])
    gesamt = sum(w for _, w in werte)
    zeilen = ["%s %s W" % (kuerzen(n, 12), zahl_de(w)) for n, w in werte[:2]]
    if kwh_heute is not None:
        zeilen.append("Heute %s kWh" % zahl_de(kwh_heute, 2))
    return {"id": "strom", "titel": "Strom", "gross": ("%s W" % zahl_de(gesamt)) if werte else "- W",
            "zeilen": zeilen[:3], "balken": -1, "alt": not live}


def seite_song(np, erreichbar, nur_wenn_spielt):
    """Gibt die Song-Seite zurück oder None (überspringen)."""
    if not erreichbar or not np:
        if nur_wenn_spielt:
            return None
        return {"id": "song", "titel": "Musik", "gross": "-", "zeilen": ["Keine Verbindung"], "balken": -1, "alt": True}
    status = str(np.get("status") or "")
    if nur_wenn_spielt and status != "playing":
        return None
    text = {"playing": "> spielt", "paused": "|| Pause"}.get(status, "Stopp")
    pos, dau = np.get("position_ms"), np.get("duration_ms")
    balken = -1
    if isinstance(pos, (int, float)) and isinstance(dau, (int, float)) and dau > 0:
        balken = max(0, min(100, int(round(pos * 100.0 / dau))))
    titel = np.get("title") or "-"
    kuenstler = np.get("artist") or ""
    return {"id": "song", "titel": "Musik", "gross": str(titel),
            "zeilen": [kuerzen(z, 21) for z in (kuenstler, text) if z], "balken": balken, "alt": False}


def seite_balkon(b, ok):
    if not b or b.get("leer"):
        return {"id": "balkon", "titel": "Balkon", "gross": "-", "zeilen": ["Keine Daten"], "balken": -1, "alt": True}
    a = b.get("aktuell") or {}
    t, f = a.get("temp"), a.get("feuchte")
    zeilen = []
    if f is not None:
        zeilen.append("Feuchte %s %%" % zahl_de(f))
    h24 = ((b.get("temp") or {}).get("kennzahlen") or {}).get("h24")
    if h24:
        zeilen.append("24h: %s / %s°C" % (zahl_de(h24["min"], 1), zahl_de(h24["max"], 1)))
    alt = (not ok) or t is None or time.time() - (b.get("stand") or 0) > 20 * 60
    return {"id": "balkon", "titel": "Balkon", "gross": ("%s°C" % zahl_de(t, 1)) if t is not None else "-",
            "zeilen": zeilen, "balken": -1, "alt": alt}


def seite_insta():
    if not insta_token():
        return {"id": "insta", "titel": "Insta", "gross": "-", "zeilen": ["kein Token"], "balken": -1, "alt": True}
    d = insta_lesen()
    n = d.get("follower")
    if not isinstance(n, int):
        return {"id": "insta", "titel": "Insta", "gross": "-", "zeilen": ["Follower", "lädt ..."], "balken": -1, "alt": True}
    zeilen = ["Follower"]
    if d.get("tag") == date.today().isoformat() and isinstance(d.get("basis"), int):
        diff = n - d["basis"]
        zeilen.append("heute %s%s" % ("+" if diff >= 0 else "-", zahl_de(abs(diff))))
    alt = bool(d.get("fehler")) and time.time() - (d.get("zeit") or 0) > 2 * 3600
    return {"id": "insta", "titel": "Insta", "gross": zahl_de(n), "zeilen": zeilen, "balken": -1, "alt": alt}


def seite_uhr(jetzt_zeit):
    return {"id": "uhr", "titel": "", "gross": jetzt_zeit.strftime("%H:%M"),
            "zeilen": ["%s %s" % (WOCHENTAGE[jetzt_zeit.weekday()], jetzt_zeit.strftime("%d.%m."))],
            "balken": -1, "alt": False}


def _song_holen():
    req = urllib.request.Request(KLANG_URL + "/api/state")
    with urllib.request.urlopen(req, timeout=SONG_TIMEOUT) as r:
        return (json.load(r).get("nowplaying") or {})


def oled_antwort():
    """Antwort für den ESP8266. Quellen laufen im Hintergrund; hier wird höchstens ~0,7 s gewartet."""
    cfg = oled_config_lesen()
    jetzt_zeit = datetime.now()
    an = [s["id"] for s in cfg["seiten"] if s["an"]]
    if "strom" in an:
        _hg_start("strom", jetzt, 4)
        _hg_start("kwh", zusammenfassung, 60)
    if "song" in an:
        _hg_start("song", _song_holen, 3)
    if "balkon" in an:
        _hg_start("balkon", balkon_auswerten, 30)
    if "insta" in an:
        insta_anstossen()
    bis = time.monotonic() + OLED_WARTEN
    seiten = []
    for sid in an:
        try:
            if sid == "strom":
                daten, ok = _hg_lesen("strom", bis)
                if daten is None:       # noch keine Antwort von Home Assistant: letzte CSV-Werte
                    _, w = letzte_csv_werte()
                    daten, ok = {"quelle": "csv", "watt": w}, False
                z, _ = _hg_lesen("kwh", bis)
                kwh_heute = sum((z or {}).get("heute_kwh", {}).values()) if z else None
                s = seite_strom(daten, ok, kwh_heute)
            elif sid == "song":
                np, ok = _hg_lesen("song", bis)
                s = seite_song(np, ok, cfg["song_nur_wenn_spielt"])
            elif sid == "balkon":
                b, ok = _hg_lesen("balkon", bis)
                s = seite_balkon(b, ok)
            elif sid == "insta":
                s = seite_insta()
            else:
                s = seite_uhr(jetzt_zeit)
        except Exception as e:
            log("OLED-Seite %s: %s: %s" % (sid, type(e).__name__, token_verbergen(str(e))[:120]))
            s = {"id": sid, "titel": sid.capitalize(), "gross": "-", "zeilen": ["Fehler"], "balken": -1, "alt": True}
        if s:
            seiten.append(s)
    return {"v": 1, "uhr": jetzt_zeit.strftime("%H:%M"), "dauer": cfg["dauer"], "abfrage": cfg["abfrage"],
            "helligkeit": cfg["helligkeit"], "aus": nacht_aktiv(cfg, jetzt_zeit), "seiten": seiten}


# ------------------------------------------------------------------ Hauptschleife
def main():
    server_starten()
    threading.Thread(target=balkon_nachtragen, daemon=True).start()
    log("Strom-Logger gestartet (Intervall %d s)" % INTERVALL)
    while True:
        jetzt_s = time.time()
        slot = (int(jetzt_s // INTERVALL) + 1) * INTERVALL  # nächste volle Minute
        time.sleep(max(0, slot - jetzt_s))
        try:
            cfg = env_lesen()
            geraete = geraete_lesen()
            zeit = datetime.fromtimestamp(slot).astimezone().isoformat(timespec="seconds")
            zeilen = messen(cfg["HA_URL"], cfg["HA_TOKEN"], geraete, zeit)
            if zeilen:
                speichern(zeilen, slot)
            else:
                log("Keine Werte verfügbar")
            if slot % BALKON_SLOT == 0:
                try:
                    balkon_messen(cfg, slot)
                except Exception as e:
                    log("Balkon-Fehler: %s: %s" % (type(e).__name__, token_verbergen(str(e))))
        except Exception as e:  # Token darf nie im Log landen
            log("Fehler: %s: %s" % (type(e).__name__, token_verbergen(str(e))))


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        sys.exit(0)
