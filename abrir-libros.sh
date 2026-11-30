#!/bin/sh
# Abre Libros Leídos en Linux desde el código fuente.  Uso:  ./abrir-libros.sh
# Requiere python3 y openpyxl (sudo apt install python3-openpyxl  o  pip install --user openpyxl).
cd "$(dirname "$0")" || exit 1
command -v python3 >/dev/null 2>&1 || { echo "Necesitas python3"; exit 1; }
python3 -c "import openpyxl" 2>/dev/null || python3 -m pip install --user openpyxl
exec python3 app/server.py --app
