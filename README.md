# 📚 Libros Leídos · Reading Log

Guarda los libros que has leído y mira tus estadísticas: filtros por año, autor, género, estrellas…,
gráficos, lista de "por leer", importar y exportar Excel/CSV y copias de seguridad automáticas.
Funciona en **Windows, macOS y Linux**, en **17 idiomas** (español, inglés, francés, alemán, italiano, portugués, neerlandés, polaco, catalán, gallego, euskera, ruso, turco, chino, japonés, coreano y árabe). Todo se queda en tu ordenador: no hay cuentas.

- **Busca los libros en Open Library** al añadirlos (autor, ISBN, año de publicación y portada) y puede completar toda tu biblioteca de una vez.
- **Goodreads y StoryGraph:** importa sus exportaciones y exporta en formato Goodreads (lo aceptan Goodreads, StoryGraph y Hardcover).
- **Hardcover:** conexión directa con tu cuenta (traer y enviar libros).
- **Estanterías:** Leyendo, Por leer, En pausa y Abandonado, con el progreso por páginas de lo que estás leyendo.
- Escala de 5 a 10 estrellas, fecha de lectura opcional, backups en Google Drive / OneDrive / Dropbox / USB.

*Keep track of the books you have read, with statistics and charts, Excel/CSV import and export, Goodreads/StoryGraph
files, a direct Hardcover connection and Open Library lookups. Windows, macOS and Linux; 17 languages (Spanish, English, French, German, Italian, Portuguese, Dutch, Polish, Catalan, Galician, Basque, Russian, Turkish, Chinese, Japanese, Korean and Arabic)
(Settings → App language). Everything stays on your computer.*

## Descargar e instalar

**➜ [Descargar la última versión](https://github.com/julian-c-dev/reading-log/releases/latest)**

| Sistema | Archivo | Cómo |
|---|---|---|
| Windows 10/11 | `LibrosLeidos-x.y.z-Windows-Setup.exe` | Ábrelo y sigue los pasos. No pide permisos de administrador. |
| Windows (sin instalar) | `LibrosLeidos-x.y.z-Windows-portable.zip` | Descomprime y abre `Libros Leidos.exe`. Los datos se guardan en esa misma carpeta (sirve para un USB). |
| macOS (Apple Silicon) | `LibrosLeidos-x.y.z-macOS.dmg` | Ábrelo y arrastra **Libros Leidos** a **Aplicaciones**. |
| Linux | `LibrosLeidos-x.y.z-Linux.tar.gz` | Descomprime y ejecuta `./install.sh`. Aparece en el menú de aplicaciones. |

### La primera vez
La app aún no está firmada digitalmente, así que el sistema avisa la primera vez:
- **Windows** ("Windows protegió su PC"): pulsa **Más información → Ejecutar de todas formas**.
- **macOS** ("no se puede abrir porque es de un desarrollador no identificado"): abre **Ajustes del Sistema → Privacidad y seguridad**, baja y pulsa **Abrir igualmente**. (En macOS antiguos: clic derecho en la app → Abrir.)

La app se abre en su propia ventana (con Chrome, Edge o Brave si los tienes; si no, en tu navegador).
Se cierra sola unos minutos después de cerrar la ventana.

## Dónde están tus datos
En **Documentos/Libros Leidos**: `data/` (tus libros en CSV), `backups/` (copias en Excel), `exports/`.
En **Ajustes** puedes ver la carpeta, hacer copias también en Google Drive, OneDrive, Dropbox, iCloud o un USB,
y elegir de 5 a 10 estrellas. Desinstalar la app **no** borra tus libros.

## Ejecutar desde el código
Necesitas Python 3.10+ y `openpyxl` (`python -m pip install openpyxl`).
- Windows: `python app/server.py` (o `Abrir Libros.bat`)
- macOS: doble clic en `Abrir Libros (Mac).command`
- Linux: `./abrir-libros.sh`

En este modo los datos se guardan junto al código (carpetas `data/`, `backups/`, `exports/`).

## Licencia
[MIT](LICENSE): libre y gratuita.

## Crear los instaladores
```
python -m pip install -r packaging/requirements.txt
python packaging/build.py
```
Cada sistema se compila en ese sistema (salen en `packaging/out/`). Lo más cómodo es subir el proyecto a GitHub:
el workflow `.github/workflows/build.yml` compila los tres y, al crear una etiqueta `v1.0.0`, los publica en una *Release*
con enlaces de descarga para poner en la web.
