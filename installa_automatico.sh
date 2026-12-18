#!/bin/zsh
# Installa (o reinstalla) l'esecuzione automatica del monitoraggio eventi I-Com.
# Ogni mattina alle 7.30: un portale di eventi + fonti fisse (Infoparlamento, 24 ORE Eventi, TEHA);
# lunedì e giovedì anche la ricerca Google; il venerdì la bozza della mail.
# Se a quell'ora il Mac è spento o in stop, l'esecuzione parte appena si riaccende.
# Uso:  zsh ~/monitor_eventi/installa_automatico.sh

CARTELLA="$HOME/monitor_eventi"
PLIST="$HOME/Library/LaunchAgents/it.icom.monitoreventi.plist"
PYTHON="$(command -v python3)"

if [ -z "$PYTHON" ]; then
  echo "ERRORE: python3 non trovato. Nessuna modifica fatta."
  exit 1
fi

mkdir -p "$HOME/Library/LaunchAgents"
launchctl unload "$PLIST" 2>/dev/null   # toglie l'eventuale versione precedente

cat > "$PLIST" <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>Label</key><string>it.icom.monitoreventi</string>
  <key>ProgramArguments</key>
  <array>
    <string>/bin/zsh</string>
    <string>-c</string>
    <string>cd "$CARTELLA" &amp;&amp; "$PYTHON" monitor.py</string>
  </array>
  <key>StartCalendarInterval</key>
  <dict><key>Hour</key><integer>7</integer><key>Minute</key><integer>30</integer></dict>
  <key>StandardOutPath</key><string>$CARTELLA/automatico.log</string>
  <key>StandardErrorPath</key><string>$CARTELLA/automatico.log</string>
</dict>
</plist>
EOF

if launchctl load "$PLIST"; then
  echo "OK: esecuzione automatica attiva ogni giorno alle 7.30."
  echo "Python usato: $PYTHON"
  echo "Eventuali errori finiranno nel file automatico.log nella cartella monitor_eventi."
else
  echo "ERRORE: non sono riuscito ad attivare l'esecuzione automatica."
fi
