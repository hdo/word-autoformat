#!/bin/sh
# Registriert das Add-In in Word für Mac (Sideloading).
# Danach Word neu starten: Start › Absatzformat prüfen.
set -e
WEF="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
mkdir -p "$WEF"
cp "$(dirname "$0")/../manifest.xml" "$WEF/autoformat-manifest.xml"
echo "Manifest kopiert nach: $WEF/autoformat-manifest.xml"
echo "Word neu starten, dann im Menüband Start › Absatzformat prüfen wählen."
