#!/usr/bin/env bash
# desinstalar.sh — remove o Extrator de Disponibilidade do sistema
set -e
APP_ID="extrator-disponibilidade"
DIR_INST="$HOME/.local/share/$APP_ID"
DIR_APP="$HOME/.local/share/applications"
DIR_ICONES="$HOME/.local/share/icons/hicolor"
DIR_BIN="$HOME/.local/bin"

rm -rf "$DIR_INST"
rm -f  "$DIR_APP/$APP_ID.desktop"
rm -f  "$DIR_ICONES/256x256/apps/$APP_ID.png" "$DIR_ICONES/512x512/apps/$APP_ID.png"
rm -f  "$DIR_BIN/$APP_ID"

command -v update-desktop-database >/dev/null 2>&1 && \
  update-desktop-database "$DIR_APP" 2>/dev/null || true
command -v gtk-update-icon-cache >/dev/null 2>&1 && \
  gtk-update-icon-cache -f -t "$DIR_ICONES" 2>/dev/null || true

echo "Extrator de Disponibilidade desinstalado (programa, ícone, lançador e comando)."
