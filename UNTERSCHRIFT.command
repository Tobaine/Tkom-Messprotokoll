#!/bin/bash
# Mac: Doppelklick (beim ersten Mal ggf. Rechtsklick > Öffnen)
cd "$(dirname "$0")"
python3 unterschrift.py
read -n 1 -s -r -p "Taste drücken zum Beenden ..."
