#!/bin/sh
# Instala Libros Leídos para este usuario (sin sudo):
#   programa en ~/.local/share/libros-leidos, acceso en el menú de aplicaciones y comando "libros-leidos".
# Tus libros se guardan en ~/Documentos/Libros Leidos (o ~/Documents/...). Para desinstalar: ./install.sh --uninstall
set -e
DEST="$HOME/.local/share/libros-leidos"
APPS="$HOME/.local/share/applications"
BIN="$HOME/.local/bin"

if [ "$1" = "--uninstall" ]; then
  rm -rf "$DEST" "$APPS/libros-leidos.desktop" "$BIN/libros-leidos"
  echo "Desinstalado. Tus libros siguen en la carpeta Documentos/Libros Leidos."
  exit 0
fi

SRC="$(cd "$(dirname "$0")" && pwd)"
mkdir -p "$DEST" "$APPS" "$BIN"
cp -r "$SRC"/. "$DEST"/
chmod +x "$DEST/Libros Leidos"
sed "s|@DEST@|$DEST|g" "$SRC/libros-leidos.desktop" > "$APPS/libros-leidos.desktop"
ln -sf "$DEST/Libros Leidos" "$BIN/libros-leidos"
command -v update-desktop-database >/dev/null 2>&1 && update-desktop-database "$APPS" || true
echo "Instalado. Búscalo como \"Libros Leídos\" en el menú de aplicaciones o ejecuta: libros-leidos"
