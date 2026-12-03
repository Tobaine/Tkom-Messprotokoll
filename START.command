#!/bin/bash
# Mac: Doppelklick (beim ersten Mal ggf. Rechtsklick > Öffnen)
cd "$(dirname "$0")"
if [ ! -d .venv ]; then python3 -m venv .venv; fi
.venv/bin/pip install -q openpyxl pypdf
.venv/bin/python messprotokoll.py "$@"
read -n 1 -s -r -p "Taste drücken zum Beenden ..."
