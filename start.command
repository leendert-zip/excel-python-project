#!/bin/sh
# One-click launcher voor macOS: dubbelklik dit bestand in Finder.
# Sleep evt. het oude .xlsx-bestand op dit bestand, of gebruik oud-bestand.xlsx in deze map.
cd "$(dirname "$0")" || exit 1

IN="$1"
if [ -z "$IN" ] && [ -f "oud-bestand.xlsx" ]; then IN="oud-bestand.xlsx"; fi
if [ -z "$IN" ]; then
    osascript -e 'display dialog "Geen invoerbestand gevonden.\n\nSleep het oude klantenbestand (.xlsx) op dit venster, of zet het in deze map als: oud-bestand.xlsx" buttons {"OK"} default button "OK" with icon caution' >/dev/null
    exit 1
fi
# Zet een relatief pad om naar absoluut (bij drag-drop kan het relatief zijn)
case "$IN" in /*) ;; *) IN="$(pwd)/$IN" ;; esac
[ -f "$IN" ] || { osascript -e "display dialog \"Bestand niet gevonden: $IN\" buttons {\"OK\"} with icon stop" >/dev/null; exit 1; }

OUT="$(dirname "$IN")/$(basename "$IN" .xlsx)-nieuw.xlsx"

PY=""
command -v python3 >/dev/null 2>&1 && PY="python3"
[ -z "$PY" ] && command -v python >/dev/null 2>&1 && PY="python"
if [ -z "$PY" ]; then
    osascript -e 'display dialog "Python 3 niet gevonden.\n\nInstalleer Python 3 via python.org (of Homebrew: brew install python) en probeer opnieuw." buttons {"OK"} default button "OK" with icon stop' >/dev/null
    exit 1
fi

if ! "$PY" -c "import openpyxl" >/dev/null 2>&1; then
    echo "openpyxl wordt geinstalleerd..."
    "$PY" -m pip install --user -r requirements.txt || {
        osascript -e 'display dialog "Installatie van openpyxl is mislukt.\nVoer handmatig uit: python3 -m pip install --user -r requirements.txt" buttons {"OK"} with icon stop' >/dev/null
        exit 1
    }
fi

echo "Invoer:  $IN"
echo "Uitvoer: $OUT"
echo
"$PY" main.py "$IN" "$OUT" || {
    osascript -e "display dialog \"Er is iets misgegaan - zie het Terminal-venster.\" buttons {\"OK\"} with icon stop" >/dev/null
    exit 1
}

echo
echo "KLAAR - het bestand wordt geopend."
echo "Vergeet niet: sla in Excel op als .xlsm NADAT je de VBA uit invoerknoppen.bas hebt geimporteerd (zie README)."
open "$OUT"
