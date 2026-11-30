#!/bin/bash
# Abre Libros Leídos en macOS desde el código fuente (doble clic en Finder).
# Requiere Python 3 (https://www.python.org/downloads/) y openpyxl.
cd "$(dirname "$0")" || exit 1
if ! command -v python3 >/dev/null 2>&1; then
  osascript -e 'display alert "Libros Leídos" message "Necesitas instalar Python 3 desde python.org"'
  exit 1
fi
python3 -c "import openpyxl" 2>/dev/null || python3 -m pip install --user openpyxl
exec python3 app/server.py --app
