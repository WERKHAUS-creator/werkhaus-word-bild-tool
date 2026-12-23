#!/bin/bash
set -e
trap 'echo "Lokaler Start fehlgeschlagen. Bitte diese Fehlermeldung weitergeben."; read -r -p "Eingabetaste zum Schließen ... " _' ERR
source_dir="$(cd "$(dirname "$0")" && pwd)"
nas_repo="$(cd "$source_dir/../Git-Repositories/WH-Word-Bild-Tool.git" && pwd)"
local_dir="$HOME/WERKHAUS-Entwicklung/WH-Word-Bild-Tool"

if ! command -v git >/dev/null 2>&1 || ! command -v node >/dev/null 2>&1 || ! command -v npm >/dev/null 2>&1; then
  echo "Git, Node.js und npm werden zum lokalen Start benötigt."
  read -r -p "Eingabetaste zum Schließen ... " _
  exit 1
fi

if [ ! -d "$local_dir/.git" ]; then
  mkdir -p "$(dirname "$local_dir")"
  echo "Kopiere den Quellstand vom NAS auf den Mac ..."
  git clone "$nas_repo" "$local_dir"
else
  if [ "$(git -C "$local_dir" remote get-url origin)" != "$nas_repo" ]; then
    echo "Die lokale Kopie verwendet eine andere Git-Gegenstelle: $local_dir"
    exit 1
  fi
  echo "Aktualisiere die lokale Kopie ..."
  git -C "$local_dir" pull --ff-only
fi

cd "$local_dir"
lock_hash="$(shasum -a 256 package-lock.json | awk '{print $1}')"
if [ ! -d node_modules ] || [ ! -f .installed-lock-hash ] || [ "$(cat .installed-lock-hash)" != "$lock_hash" ]; then
  echo "Installiere die benötigten Pakete auf dem Mac ..."
  npm ci
  printf '%s\n' "$lock_hash" > .installed-lock-hash
fi

echo "Starte WERKHAUS Word & Bild lokal ..."
npm run start:local

echo "Öffne die lokale Oberfläche ..."
open "https://localhost:3001/taskpane.html"
echo "Zum Beenden im Terminal: npm run stop:local"
read -r -p "Eingabetaste zum Schließen ... " _
