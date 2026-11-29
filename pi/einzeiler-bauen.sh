#!/bin/bash
# Baut einen einzigen Shell-Befehl zum Einfügen ins SSH-Terminal des Pi.
# Ergebnis: einzeiler.txt (enthält kein Token)
set -e
cd "$(dirname "$0")"
PAKET=$(COPYFILE_DISABLE=1 tar --no-xattrs --no-mac-metadata -czf - --exclude=einzeiler.txt --exclude=einzeiler-bauen.sh --exclude='*.bak-*' --exclude=__pycache__ --exclude=.DS_Store \
  stromlog.py geraete.example.json $(ls geraete.json 2>/dev/null) stromlog.service env.example installieren.sh web | base64 | tr -d '\n')
echo "rm -rf /tmp/stromlog-inst && mkdir -p /tmp/stromlog-inst && echo '$PAKET' | base64 -d | tar -xzf - -C /tmp/stromlog-inst && bash /tmp/stromlog-inst/installieren.sh" > einzeiler.txt
echo "Fertig: $(pwd)/einzeiler.txt ($(wc -c < einzeiler.txt | tr -d ' ') Zeichen)"
