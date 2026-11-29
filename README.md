# strom-logger

Logs the power consumption of Tuya smart plugs (read through Home Assistant) once a minute on a Raspberry Pi, serves a small web dashboard, and builds Excel workbooks (consumption, costs, charts) on a Mac. A balcony thermometer (temperature, humidity, battery) is logged the same way. Deutsche Kurzfassung: see [below](#deutsch).

![strom-logger setup: Tuya smart plugs and a balcony thermometer feed Home Assistant, a Raspberry Pi logs them every 60 s and serves a web dashboard, a Mac builds Excel workbooks](docs/setup.svg)

_Illustration of the complete setup._

## Architecture

```
Tuya plugs --(Tuya Local)--> Home Assistant --(REST, token)--> pi/stromlog.py  (Raspberry Pi)
                                                                 |  CSV files per month (~/stromlog/daten)
                                                                 |  web dashboard + CSV download on port 8091
                                                                 v
                                      mac/pi_abfrage.py / excel_bauen.py  (Mac)  --> Stromverbrauch.xlsx, Balkon-Thermometer.xlsx
```

- **Pi side** (`pi/stromlog.py`, Python standard library only): every 60 s it reads the configured Home Assistant entities (watt, volt, milliamp, kWh counter per plug), appends them to monthly CSV files `strom-YYYY-MM.csv` / `balkon-YYYY-MM.csv`, and serves a dashboard (`pi/web/`) plus the CSV folder under `/daten/` on port 8091. The read-only server has no password protection.
- **Mac side** (`mac/`, needs `openpyxl`): downloads the CSV files from the Pi and writes the workbooks. Excel calculates consumption and costs itself with formulas. If the Pi is unreachable, the last downloaded copy in `mac/daten/` is used.
- Extras in the logger: a JSON API for a small ESP8266 OLED display (`/api/oled`, `/api/oled-config`, optional Instagram follower page via `IG_TOKEN` and `IG_USER_ID`) and a pass-through of `/medien/` to a separate local music/EQ app (`STROMLOG_KLANG_URL`, default `http://127.0.0.1:8080`). Both are optional and specific to the author's setup.

## Requirements

- Home Assistant with the plugs and sensors already integrated (the author uses Tuya Local), and a long-lived access token.
- Raspberry Pi (or any Linux box) with Python 3 and systemd (user service).
- Mac with Python 3 and `openpyxl` (`pip install openpyxl`). Excel 2019 or newer.

## Setup on the Pi

1. In Home Assistant create a long-lived access token (Profile, Security tab).
2. Configure your devices: copy `pi/geraete.example.json` to `pi/geraete.json` and replace the `REPLACE_ME_...` entity IDs (`watt`, `volt`, `strom_ma` in milliamps, `kwh`) with your own. The `balkon` section holds the thermometer entities; `ab` ignores values before that timestamp. `pi/geraete.json` is git-ignored.
3. Install, either
   - copy the `pi/` folder to the Pi and run `./installieren.sh`, or
   - on the Mac run `pi/einzeiler-bauen.sh` (creates `pi/einzeiler.txt`, a single shell command with the whole package, no token inside), paste its content into an SSH session on the Pi.
4. The installer copies the files to `~/stromlog`, installs and starts the systemd user service `stromlog` (`pi/stromlog.service`, with linger enabled), and creates `~/stromlog/.env` from `pi/env.example` if missing. Edit it:
   ```
   nano ~/stromlog/.env     # set HA_URL and HA_TOKEN
   systemctl --user restart stromlog
   ```
5. After 1-2 minutes `ls ~/stromlog/daten` should show a CSV. Errors go to `~/stromlog/stromlog.log`. Dashboard: `http://<pi-address>:8091`.

Optional environment variables for the logger: `STROMLOG_DIR`, `STROMLOG_INTERVALL` (seconds), `STROMLOG_PORT`, `STROMLOG_KLANG_URL`.

## Building the Excel files (Mac)

Point the scripts at your Pi (default is `http://raspberrypi.local:8091/daten/`):

```
export STROMLOG_PI_URL="http://<pi-address>:8091/daten/"
cd mac
python3 excel_bauen.py      # Stromverbrauch.xlsx in the project folder
python3 pi_abfrage.py       # both workbooks (power + balcony thermometer); --offline uses the local copy
```

On macOS you can also double-click `mac/Strom-Excel aktualisieren.command` or `mac/Pi-Abfrage.command` (set `STROMLOG_PI_URL` in your shell profile or edit the script). Close the workbook in Excel first.

In the workbook, the sheet **Einstellungen** holds the electricity price (EUR/kWh) and the maximum gap in minutes (longer gaps are not extrapolated as consumption). Sheets: overview, settings, measurements, days, months, raw data.

### Try it with fake data

```
cd mac
python3 testdaten_erzeugen.py                 # synthetic data, 3 days
python3 excel_bauen.py --offline --testdaten  # -> Stromverbrauch-TEST.xlsx
```

## Privacy and security notes

- The Home Assistant token lives only in `~/stromlog/.env` on the Pi (mode 600) and is masked in logs.
- `.xlsx` files, CSV data, `.env` and `pi/geraete.json` are git-ignored; do not commit your own measurements.
- The web server on port 8091 is unauthenticated: use it only in a trusted home network.

## License

MIT, see [LICENSE](LICENSE).

## Deutsch

Der Strom-Logger misst jede Minute den Verbrauch von Tuya-Steckdosen (über Home Assistant) auf einem Raspberry Pi, zeigt ein Dashboard im Browser (Port 8091) und baut am Mac Excel-Dateien mit Verbrauch, Kosten und Diagrammen. Einrichtung: `pi/geraete.example.json` nach `pi/geraete.json` kopieren und eigene Entitäten eintragen, `pi/installieren.sh` oder den Einzeiler (`pi/einzeiler-bauen.sh`) auf dem Pi ausführen, Token in `~/stromlog/.env` eintragen, danach am Mac `STROMLOG_PI_URL` setzen und `mac/pi_abfrage.py` bzw. die `.command`-Dateien starten. Den Strompreis ändert man im Excel-Blatt „Einstellungen“.
