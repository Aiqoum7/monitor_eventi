#!/bin/zsh
# Lancia la ricerca degli eventi e prepara la bozza della mail. Basta un doppio clic.
cd "$HOME/monitor_eventi" || exit 1
echo "Ricerca eventi in corso: può richiedere qualche minuto. Non chiudere questa finestra."
echo
python3 monitor.py --mail 2>&1 | grep -v "non pertinente"
echo
echo "FINITO. Puoi chiudere questa finestra."
