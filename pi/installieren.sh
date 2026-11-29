#!/bin/bash
# Installiert den Strom-Logger als systemd-User-Dienst. Mehrfaches Ausführen ist unschädlich.
set -e
QUELLE="$(cd "$(dirname "$0")" && pwd)"
ZIEL="$HOME/stromlog"

mkdir -p "$ZIEL/daten" "$HOME/.config/systemd/user"
cp "$QUELLE/stromlog.py" "$ZIEL/stromlog.py"
# Geräteliste: eigene geraete.json nie überschreiben; sonst Vorlage kopieren
if [ ! -f "$ZIEL/geraete.json" ]; then
  if [ -f "$QUELLE/geraete.json" ]; then cp "$QUELLE/geraete.json" "$ZIEL/geraete.json"
  else cp "$QUELLE/geraete.example.json" "$ZIEL/geraete.json"
       echo "Neu angelegt: $ZIEL/geraete.json (Vorlage) -> bitte Entitäten eintragen: nano ~/stromlog/geraete.json"
  fi
fi
mkdir -p "$ZIEL/web"
cp "$QUELLE"/web/* "$ZIEL/web/"
cp "$QUELLE/stromlog.service" "$HOME/.config/systemd/user/stromlog.service"

if [ ! -f "$ZIEL/.env" ]; then
  cp "$QUELLE/env.example" "$ZIEL/.env"
  echo "Neu angelegt: $ZIEL/.env  -> bitte Token eintragen: nano ~/stromlog/.env"
fi
chmod 600 "$ZIEL/.env"

# Dienst läuft auch ohne Anmeldung (Linger), falls noch nicht aktiv
loginctl enable-linger "$USER" 2>/dev/null || true

systemctl --user daemon-reload
systemctl --user enable --now stromlog.service
systemctl --user restart stromlog.service
sleep 2
systemctl --user --no-pager status stromlog.service | head -n 6 || true
echo "Fertig. Log: $ZIEL/stromlog.log"
