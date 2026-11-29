#!/bin/bash
set -e
cd "$(dirname "$0")"

if ! command -v node >/dev/null 2>&1 || ! command -v npm >/dev/null 2>&1; then
  echo "Node.js und npm werden zum lokalen Start benötigt."
  read -r -p "Eingabetaste zum Schließen ... " _
  exit 1
fi

if [ ! -f node_modules/webpack/bin/webpack.js ]; then
  echo "Abhängigkeiten fehlen. Installiere sie mit npm ci ..."
  npm ci
fi

echo "Starte WERKHAUS Word & Bild lokal ..."
npm run start:local

echo "Öffne die lokale Oberfläche ..."
open "https://localhost:3001/taskpane.html"
echo "Zum Beenden im Terminal: npm run stop:local"
read -r -p "Eingabetaste zum Schließen ... " _
