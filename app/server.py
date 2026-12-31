"""Libros Leídos – registro de los libros que has leído.
Sirve app/index.html y lee/escribe los CSV de data/. Funciona en Windows, macOS y Linux.

Ejecutar:  python app/server.py            (abre una ventana)
           python app/server.py --app      (se para solo 5 min después de cerrar la ventana)
           python app/server.py --no-browser
Datos:     junto al programa si hay una carpeta "data" al lado (modo portátil, o al ejecutarlo desde el código),
           si no en Documentos/Libros Leidos. La variable de entorno LIBROS_DATA lo cambia.
Solo escucha en 127.0.0.1: nada sale de este ordenador.
"""
import base64
import csv
import io
import json
import os
import re
import shutil
import socket
import subprocess
import sys
import threading
import time
import unicodedata
import webbrowser
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

VERSION = "1.1.1"
PORT = next((int(a.split("=", 1)[1]) for a in sys.argv if a.startswith("--port=")), 8767)  # --port= only for testing
IS_WIN, IS_MAC = sys.platform == "win32", sys.platform == "darwin"
FROZEN = getattr(sys, "frozen", False)  # True inside the PyInstaller build (.exe / .app)
# index.html and icons: next to this file, or inside the PyInstaller bundle
APP_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
PROGRAM_DIR = os.path.dirname(sys.executable) if FROZEN else os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def documents_dir():
    if IS_WIN:
        try:  # real "Documents" folder, even when it was moved (e.g. to OneDrive)
            import ctypes
            from ctypes import wintypes
            buf = ctypes.create_unicode_buffer(wintypes.MAX_PATH)
            if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buf) == 0 and buf.value:
                return buf.value
        except Exception:
            pass
    elif not IS_MAC:
        try:
            out = subprocess.run(["xdg-user-dir", "DOCUMENTS"], capture_output=True, text=True, timeout=5).stdout.strip()
            if out and os.path.isdir(out):
                return out
        except (OSError, subprocess.SubprocessError):
            pass
    d = os.path.join(os.path.expanduser("~"), "Documents")
    return d if os.path.isdir(d) else os.path.expanduser("~")


def find_root():
    """Folder that holds data/, backups/, exports/ and settings."""
    if os.environ.get("LIBROS_DATA"):
        return os.path.abspath(os.path.expanduser(os.environ["LIBROS_DATA"]))
    if not FROZEN or os.path.isdir(os.path.join(PROGRAM_DIR, "data")) or os.path.exists(os.path.join(PROGRAM_DIR, "portable.txt")):
        return PROGRAM_DIR  # run from the source folder, or portable copy
    return os.path.join(documents_dir(), "Libros Leidos")


ROOT = find_root()
os.makedirs(ROOT, exist_ok=True)
DATA_DIR = os.path.join(ROOT, "data")
CSV_BACKUP_DIR = os.path.join(ROOT, "_backups")   # copia de cada CSV antes de guardar
XLSX_BACKUP_DIR = os.path.join(ROOT, "backups")   # backups automáticos en Excel
EXPORT_DIR = os.path.join(ROOT, "exports")
# Settings: app/settings.json in the source folder (as it has always been), else settings.json in ROOT
_old_settings = os.path.join(ROOT, "app", "settings.json")
SETTINGS = _old_settings if os.path.isdir(os.path.join(ROOT, "app")) and not FROZEN else os.path.join(ROOT, "settings.json")
CSV_BACKUP_KEEP = 60
XLSX_BACKUP_KEEP = 30

FILES = {
    # date_read = YYYY-MM-DD (optional; year is kept in sync with it), cover = Open Library cover id
    "books": ("data/books.csv", ["id", "title", "author", "language", "rating", "type", "form", "genre", "year", "notes",
                                 "date_read", "isbn", "pub_year", "cover"]),
    # owned = "" (no lo tengo) | "fisico" | "digital" | "ambos" | "si" (lo tengo, formato sin especificar)
    # shelf = "" (Por leer) | "reading" (Leyendo) | "paused" (En pausa) | "dnf" (Abandonado)
    # page / pages = página por la que vas / páginas del libro (progreso de lectura; opcional)
    # language … cover: same meaning as in books (kept so a book keeps its data when it moves between shelves and the library)
    "to_read": ("data/to_read.csv", ["id", "title", "author", "owned", "notes", "added", "shelf", "page", "pages",
                                     "language", "type", "form", "genre", "isbn", "pub_year", "cover"]),
}
SHELVES = ("", "reading", "paused", "dnf")
SHELF_LABEL = {"": "Por leer", "reading": "Leyendo", "paused": "En pausa", "dnf": "Abandonado"}
SHELF_LABEL_EN = {"": "To read", "reading": "Reading", "paused": "Paused", "dnf": "Did not finish"}
# Goodreads / StoryGraph exclusive shelves <-> ours
SHELF_TO_SOCIAL = {"": "to-read", "reading": "currently-reading", "paused": "paused", "dnf": "did-not-finish"}
# Hardcover status_id: 1 Want to Read, 2 Currently Reading, 3 Read, 4 Paused, 5 Did Not Finish
HC_STATUS = {"": 1, "reading": 2, "paused": 4, "dnf": 5}
# Notes that older versions wrote on import instead of a shelf ("Leyendo ahora · …", "En pausa · …")
LEGACY_SHELF_NOTE = re.compile(r"^\s*(Leyendo ahora|Reading now|En pausa|Paused)\s*(?:·\s*|$)", re.I)
save_lock = threading.Lock()   # one writer at a time (page saves and background jobs)
OWNED_LABEL = {"fisico": "Físico", "digital": "Digital", "ambos": "Físico y digital", "si": "Sí"}


def parse_shelf(v):
    """'Leyendo' / 'currently-reading' / 'En pausa' / 'DNF' / 'Abandonado'… -> reading | paused | dnf | '' (por leer)."""
    p = _plain(v)
    if not p:
        return ""
    if p in SHELVES:
        return p
    if any(k in p for k in ("abandon", "dnf", "didnotfinish", "notfinish", "sinterminar", "dejado")):
        return "dnf"
    if any(k in p for k in ("pausa", "paused", "hold", "aparcado")):
        return "paused"
    if any(k in p for k in ("leyendo", "reading", "currently", "enprogreso", "inprogress", "empezado")):
        return "reading"
    return ""


def fix_shelf(r):
    """Fill shelf/page/pages in an older or imported "to read" row; move legacy "Leyendo ahora" notes to the shelf."""
    r = dict(r)
    r["shelf"] = parse_shelf(r.get("shelf"))
    notes = cell_text(r.get("notes"))
    m = LEGACY_SHELF_NOTE.match(notes)
    if m:
        if not r["shelf"]:
            r["shelf"] = "paused" if _plain(m.group(1)) in ("enpausa", "paused") else "reading"
        r["notes"] = notes[m.end():].strip()
    pages = to_int(r.get("pages"), 1, 100000)
    page = to_int(r.get("page"), 0, 100000)
    if pages and page != "" and page > pages:
        page = pages
    r["pages"], r["page"] = pages, page
    return r


def parse_owned(v):
    p = _plain(v)
    if not p or p in ("no", "false", "0"):
        return ""
    if "ambos" in p or "both" in p or ("fisic" in p and "digit" in p) or ("physic" in p and "digit" in p):
        return "ambos"
    if any(k in p for k in ("fisic", "papel", "physical", "paper", "libro")):
        return "fisico"
    if any(k in p for k in ("digit", "ebook", "kindle", "epub", "pdf")):
        return "digital"
    return "si"

LEGEND_ES = {"7": "Obra maestra / Me ha marcado", "6": "Me ha gustado mucho / lo volvería a leer", "5": "Me ha gustado",
             "4": "Se deja leer", "3": "Meeehh", "2": "No me ha gustado", "1": "No me ha gustado nada",
             "8": "", "9": "", "10": ""}
LEGEND_EN = {"7": "Masterpiece / it stayed with me", "6": "Loved it / would read again", "5": "Liked it",
             "4": "It was OK", "3": "Meh", "2": "Didn't like it", "1": "Hated it", "8": "", "9": "", "10": ""}
# Interface languages (index.html loads i18n_<code>.js; LANGS further down is the book languages). Excel/CSV files are written in Spanish for "es" and in
# English for every other language; the default star legend follows the language.
UI_LANGS = ("es", "en", "fr", "de", "it", "pt", "nl", "pl", "ca", "gl", "ru", "tr", "eu", "zh", "ja", "ko", "ar")
LEGENDS = {"es": LEGEND_ES, "en": LEGEND_EN}
for _code, _texts in {
    "fr": ["Je n'ai pas aimé du tout", "Je n'ai pas aimé", "Bof", "Ça se laisse lire", "J'ai aimé",
           "J'ai adoré / je le relirais", "Chef-d'œuvre / il m'a marqué"],
    "de": ["Hat mir gar nicht gefallen", "Hat mir nicht gefallen", "Mäh", "Ganz okay", "Hat mir gefallen",
           "Hat mir sehr gefallen / würde ich wieder lesen", "Meisterwerk / hat mich geprägt"],
    "it": ["Non mi è piaciuto per niente", "Non mi è piaciuto", "Mah", "Si lascia leggere", "Mi è piaciuto",
           "Mi è piaciuto molto / lo rileggerei", "Capolavoro / mi ha segnato"],
    "pt": ["Não gostei nada", "Não gostei", "Meh", "Dá para ler", "Gostei",
           "Gostei muito / leria de novo", "Obra-prima / me marcou"],
    "nl": ["Helemaal niet leuk", "Niet leuk", "Meh", "Leest wel weg", "Leuk",
           "Heel goed / zou ik herlezen", "Meesterwerk / heeft indruk gemaakt"],
    "pl": ["Zupełnie mi się nie podobała", "Nie podobała mi się", "Takie sobie", "Da się czytać", "Podobała mi się",
           "Bardzo mi się podobała / przeczytam ponownie", "Arcydzieło / zostało ze mną"],
    "ca": ["No m'ha agradat gens", "No m'ha agradat", "Meeeh", "Es deixa llegir", "M'ha agradat",
           "M'ha agradat molt / el tornaria a llegir", "Obra mestra / m'ha marcat"],
    "gl": ["Non me gustou nada", "Non me gustou", "Meeeh", "Déixase ler", "Gustoume",
           "Gustoume moito / volveríao ler", "Obra mestra / marcoume"],
    "ru": ["Совсем не понравилась", "Не понравилась", "Так себе", "Читать можно", "Понравилась",
           "Очень понравилась / хочется перечитать", "Шедевр / запомнилась навсегда"],
    "tr": ["Hiç beğenmedim", "Beğenmedim", "Eh işte", "Okunur", "Beğendim",
           "Çok beğendim / yeniden okurum", "Başyapıt / iz bıraktı"],
    "eu": ["Ez zait batere gustatu", "Ez zait gustatu", "Meeeh", "Irakurtzen da", "Gustatu zait",
           "Asko gustatu zait / berriro irakurriko nuke", "Maisulana / arrastoa utzi dit"],
    "ar": ["لم يعجبني إطلاقًا", "لم يعجبني", "عادي جدًا", "مقبول", "أعجبني",
           "أعجبني كثيرًا / سأعيد قراءته", "تحفة / ترك أثرًا فيّ"],
    "zh": ["非常不喜欢", "不喜欢", "一般般", "还能读", "喜欢", "非常喜欢 / 还会再读", "杰作 / 印象深刻"],
    "ja": ["まったく好きになれなかった", "好きになれなかった", "いまいち", "まあまあ読める", "好き",
           "とても好き / また読みたい", "傑作 / 心に残った"],
    "ko": ["전혀 마음에 들지 않았다", "마음에 들지 않았다", "그저 그랬다", "읽을 만했다", "좋았다",
           "아주 좋았다 / 다시 읽고 싶다", "걸작 / 깊이 남았다"],
}.items():
    LEGENDS[_code] = {**{str(i + 1): t for i, t in enumerate(_texts)}, "8": "", "9": "", "10": ""}

DEFAULT_SETTINGS = {
    "lang": "",       # one of LANGS ("" = not chosen yet: the page uses the system language)
    "max_stars": 7,   # escala de puntuación: de 5 a 10 estrellas
    "hidden_cards": [],  # tarjetas de Resumen / Estadísticas que el usuario ha ocultado
    "backup_days": 7,  # cada cuántos días se guarda un backup en Excel (0 = nunca automático)
    # filtros visibles en la barra de la Biblioteca / Estadísticas (orden fijo en la página)
    "filters": ["q", "year", "author", "stars", "form", "genre", "lang", "type"],
    # Formatos (campo "type" de cada libro): id fijo + nombre. Nombre "" = el de serie, traducido por la página.
    "formats": [{"id": "BOOK", "name": ""}, {"id": "COMIC", "name": ""}],
    "legend": {
        "7": "Obra maestra / Me ha marcado",
        "6": "Me ha gustado mucho / lo volvería a leer",
        "5": "Me ha gustado",
        "4": "Se deja leer",
        "3": "Meeehh",
        "2": "No me ha gustado",
        "1": "No me ha gustado nada",
        "8": "", "9": "", "10": "",
    },
}


# ---------- helpers ----------
def cell_text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()


def to_int(v, lo=None, hi=None):
    s = cell_text(v)
    m = re.search(r"-?\d+", s)
    if not m:
        return ""
    n = int(m.group())
    if (lo is not None and n < lo) or (hi is not None and n > hi):
        return ""
    return n


def parse_rating(v):
    """'****' / '4*' / '★★★★' / 4 / '4' -> 4 (1..10), else ''."""
    s = cell_text(v)
    if not s:
        return ""
    stars = s.count("*") + s.count("★")
    if stars and not re.search(r"\d", s):
        return min(stars, 10)
    return to_int(s, 1, 10)


def norm_key(title, author):
    def n(s):
        s = unicodedata.normalize("NFKD", cell_text(s).lower())
        s = "".join(c for c in s if not unicodedata.combining(c))
        return re.sub(r"[^a-z0-9]+", "", s)
    return n(title) + "|" + n(author)


def read_csv(key):
    path = os.path.join(ROOT, FILES[key][0])
    if not os.path.exists(path):
        return []
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    if key == "to_read":  # files from older versions have no shelf/page/pages columns
        rows = [{c: cell_text(v) for c, v in fix_shelf(r).items() if c is not None} for r in rows]
    return rows


def parse_date(v):
    """2021-03-14 / 2021/03/14 / 14/03/2021 / Excel date -> '2021-03-14', else ''."""
    s = cell_text(v)[:19]
    m = re.match(r"((?:19|20)\d{2})[-/.](\d{1,2})[-/.](\d{1,2})", s)
    if m:
        y, mo, d = m.groups()
    else:
        m = re.match(r"(\d{1,2})[-/.](\d{1,2})[-/.]((?:19|20)\d{2})", s)
        if not m:
            return ""
        d, mo, y = m.groups()
    try:
        return datetime(int(y), int(mo), int(d)).strftime("%Y-%m-%d")
    except ValueError:
        return ""


def clean_isbn(v):
    v = re.sub(r"[^0-9Xx]", "", cell_text(v)).upper()
    return v if len(v) in (10, 13) else ""


FORMAT_DEFAULT_NAMES = {"BOOK": ("Libro", "Book"), "COMIC": ("Cómic", "Comic")}


def format_name(f, en=False):
    if f.get("name"):
        return f["name"]
    d = FORMAT_DEFAULT_NAMES.get(f["id"])
    return d[1 if en else 0] if d else f["id"].title()


def format_id_for(value, formats):
    """'Cómic', 'comic', 'COMIC' or a custom name -> the format id. Unknown values -> None."""
    p = _plain(value)
    if not p:
        return "BOOK"
    for f in formats:
        names = {_plain(f["id"]), _plain(format_name(f)), _plain(format_name(f, True))}
        names |= {_plain(n) for n in FORMAT_DEFAULT_NAMES.get(f["id"], ())}
        if p in names:
            return f["id"]
    return None


def new_format_id(name, formats):
    base = re.sub(r"[^A-Z0-9]+", "_", unicodedata.normalize("NFKD", name).encode("ascii", "ignore").decode().upper()).strip("_")[:24] or "F"
    used, i, fid = {f["id"] for f in formats}, 2, base
    while fid in used:
        fid, i = f"{base}_{i}", i + 1
    return fid


NOTES_MAX = 1000  # characters per note (same limit as the form in index.html)
GENRE_MAX_TAGS, GENRE_MAX_LEN = 5, 100  # genre tags per book and characters per tag (same as the form)


def clean(key, rows):
    cols = FILES[key][1]
    out = []
    used = set()
    next_id = max([to_int(r.get("id")) or 0 for r in rows] + [0]) + 1
    settings = load_settings()
    top = settings["max_stars"]
    formats = settings["formats"]
    added_format = False
    for r in rows:
        if key == "to_read" and "owned" not in r:
            r = dict(r, owned=r.get("flag", ""))  # older files / imports used "flag" (YES)
        r = {c: cell_text(r.get(c)) for c in cols}
        if not r["title"]:
            continue
        rid = to_int(r["id"], 1)
        if not rid or rid in used:
            rid = next_id
            next_id += 1
        used.add(rid)
        r["id"] = rid
        if key == "books":
            r["language"] = r["language"].upper()
            fid = format_id_for(r["type"], formats)
            if fid is None:  # a format we don't know yet (from an import): add it to the list
                fid = new_format_id(r["type"], formats)
                formats.append({"id": fid, "name": r["type"].strip()[:40]})
                added_format = True
            r["type"] = fid
            # Género / Forma: primera letra en mayúscula ("aventuras" -> "Aventuras"; "ISS", "Social Media" se quedan igual)
            tags, seen = [], set()
            for t in r["genre"].split(","):
                t = t.strip()
                t = t[:1].upper() + t[1:]
                if t and t.lower() not in seen:
                    seen.add(t.lower())
                    tags.append(t)
            r["genre"] = ", ".join(tags)
            r["form"] = r["form"][:1].upper() + r["form"][1:]
            r["rating"] = parse_rating(r["rating"])
            if r["rating"] and r["rating"] > top:
                r["rating"] = top
            r["date_read"] = parse_date(r["date_read"])
            r["year"] = int(r["date_read"][:4]) if r["date_read"] else to_int(r["year"], 1900, 2200)
            r["isbn"] = clean_isbn(r["isbn"])
            r["pub_year"] = to_int(r["pub_year"], -3000, 2200)
            c = cell_text(r["cover"])
            r["cover"] = c if re.fullmatch(r"u[0-9a-f]{12,40}", c) else (to_int(c, 1) or "")
        else:
            r["owned"] = parse_owned(r["owned"])
            r.update({k: v for k, v in fix_shelf(r).items() if k in ("shelf", "notes", "page", "pages")})
            r["language"] = r["language"].upper()
            r["type"] = format_id_for(r["type"], formats) or "BOOK" if r["type"] else ""
            r["isbn"] = clean_isbn(r["isbn"])
            r["pub_year"] = to_int(r["pub_year"], -3000, 2200)
            c = cell_text(r["cover"])
            r["cover"] = c if re.fullmatch(r"u[0-9a-f]{12,40}", c) else (to_int(c, 1) or "")
        r["notes"] = r["notes"][:NOTES_MAX].rstrip()
        if "genre" in r:  # at most GENRE_MAX_TAGS tags of GENRE_MAX_LEN characters (same limits as the form)
            r["genre"] = ", ".join([t.strip()[:GENRE_MAX_LEN].strip() for t in str(r["genre"] or "").split(",") if t.strip()][:GENRE_MAX_TAGS])
        out.append(r)
    if key == "books":
        out.sort(key=lambda r: (r["year"] == "", r["year"] or 0, r["author"].lower(), r["title"].lower()))
    if added_format:
        settings["formats"] = formats
        save_settings(settings)
    return out


def write_csv(key, rows):
    rel, cols = FILES[key]
    path = os.path.join(ROOT, rel)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    if os.path.exists(path):
        os.makedirs(CSV_BACKUP_DIR, exist_ok=True)
        base = os.path.basename(rel).replace(".csv", "")
        shutil.copy2(path, os.path.join(CSV_BACKUP_DIR, f"{base}_{datetime.now():%Y%m%d-%H%M%S}.csv"))
        old = sorted(f for f in os.listdir(CSV_BACKUP_DIR) if f.startswith(base + "_"))
        for f in old[:-CSV_BACKUP_KEEP]:
            os.remove(os.path.join(CSV_BACKUP_DIR, f))
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, cols)
        w.writeheader()
        w.writerows(rows)
    os.replace(tmp, path)


def load_settings():
    s = json.loads(json.dumps(DEFAULT_SETTINGS))
    saved = {}
    if os.path.exists(SETTINGS):
        with open(SETTINGS, encoding="utf-8") as f:
            saved = json.load(f)
        s.update({k: v for k, v in saved.items() if k != "legend"})
    if s.get("lang") in LEGENDS and s.get("lang") != "es":
        s["legend"] = dict(LEGENDS[s["lang"]])
    s["legend"].update(saved.get("legend") or {})
    return s


def lang():
    """Language of the Excel/CSV files: Spanish, or English for every other interface language."""
    return "es" if load_settings().get("lang", "es") in ("es", "") else "en"


def save_settings(s):
    with open(SETTINGS, "w", encoding="utf-8") as f:
        json.dump(s, f, indent=2, ensure_ascii=False)


# ---------- Excel import ----------
HEADER_ALIASES = {
    "title": ["titulo", "title", "libro", "obra"],
    "author": ["autor", "author", "autora", "escritor"],
    "language": ["idioma", "language", "lengua", "lang"],
    "rating": ["puntuacion", "estrellas", "rating", "stars", "nota", "valoracion"],
    "type": ["tipo", "type", "formato", "format"],
    "form": ["tipodeobra", "forma", "form", "worktype", "categoria"],
    "genre": ["genero", "genre", "generos", "tema"],
    "year": ["ano", "year", "anoleido", "leido", "anodelectura"],
    "date_read": ["fechaleido", "fechadelectura", "fecha", "dateread", "datefinished", "finished"],
    "isbn": ["isbn", "isbn13", "isbn10"],
    "pub_year": ["anopublicacion", "anodepublicacion", "publicado", "yearpublished", "publicationyear", "published",
                 "originalpublicationyear"],
    "notes": ["notas", "notes", "comentarios", "comentario"],
    "flag": ["lotengo", "tengo", "loten", "owned", "marcado", "flag"],
    "shelf": ["estanteria", "shelf", "estado", "status", "exclusiveshelf", "readstatus"],
    "page": ["pagina", "page", "paginaactual", "currentpage", "voyporlapagina"],
    "pages": ["paginas", "pages", "numerodepaginas", "numberofpages", "totalpaginas", "totalpages"],
}


def _plain(s):
    s = unicodedata.normalize("NFKD", cell_text(s).lower())
    return re.sub(r"[^a-z]", "", "".join(c for c in s if not unicodedata.combining(c)))


def header_map(row):
    """If row looks like a header, return {field: column index}."""
    m = {}
    for i, v in enumerate(row):
        p = _plain(v)
        for field, names in HEADER_ALIASES.items():
            if p in names and field not in m:
                m[field] = i
    # 'Estrellas' and 'Puntuación' both map to rating: prefer the numeric one if both exist
    return m if "title" in m and ("author" in m or len(m) >= 3) else None


LANGS = {"SPA", "ENG", "POR", "FRA", "ITA", "GER", "DEU", "CAT", "GAL", "EUS", "ESP", "EN", "ES"}


def looks_like_original(row):
    """Julián's original layout: author, title, lang, stars, stars2, type, form, genre, year."""
    vals = [cell_text(v) for v in row] + [""] * 9
    return bool(vals[0] and vals[1]) and (vals[2].upper() in LANGS or (vals[3] and set(vals[3]) <= {"*"}))


def read_upload(name, data):
    """Return [(sheet name, rows)] from an uploaded .xlsx or .csv file."""
    base, ext = os.path.splitext(os.path.basename(name or "archivo"))
    if ext.lower() in (".csv", ".txt", ".tsv"):
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                text = data.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        sample = text[:5000]
        try:
            delim = csv.Sniffer().sniff(sample, delimiters=";,\t|").delimiter
        except csv.Error:
            delim = ";" if sample.count(";") > sample.count(",") else ","
        return [(base, list(csv.reader(io.StringIO(text), delimiter=delim)))]
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    return [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets]


def from_five(x):
    """Rating out of 5 (Goodreads, StoryGraph, Hardcover; may have decimals) -> this app's scale."""
    try:
        x = float(str(x).replace(",", ".") or 0)
    except ValueError:
        return ""
    if x <= 0:
        return ""
    top = load_settings()["max_stars"]
    return max(1, min(top, round(x * top / 5)))


def to_five(r, halves=False):
    """This app's rating -> out of 5 (whole stars, or halves for Hardcover)."""
    r = to_int(r, 1, 10)
    if not r:
        return 0
    x = r * 5 / load_settings()["max_stars"]
    return max(0.5, round(x * 2) / 2) if halves else max(1, round(x))


def year_of(*dates):
    for d in dates:
        m = re.search(r"(19|20)\d{2}", cell_text(d))
        if m:
            return m.group(0)
    return ""


def parse_social(rows):
    """Goodreads ("Exclusive Shelf") or StoryGraph ("Read Status") library export -> (books, to_read, source)."""
    head = [cell_text(h) for h in rows[0]]
    idx = {h.strip().lower(): i for i, h in enumerate(head)}
    if "exclusive shelf" in idx:
        source = "Goodreads"
    elif "read status" in idx:
        source = "StoryGraph"
    else:
        return None

    def g(row, *names):
        for n in names:
            i = idx.get(n.lower())
            if i is not None and i < len(row):
                v = cell_text(row[i])
                if v:
                    return v
        return ""
    exclusive = {"read", "to-read", "currently-reading", "did-not-finish", "dnf", "paused", "abandoned", "on-hold"}
    books, to_read = [], []
    for row in rows[1:]:
        title = g(row, "Title")
        if not title:
            continue
        author = g(row, "Author", "Authors")
        shelf = g(row, "Exclusive Shelf", "Read Status").lower()
        notes = " · ".join(x for x in (g(row, "Private Notes"), g(row, "My Review", "Review")) if x)
        if source == "Goodreads":
            tags = [t.strip() for t in g(row, "Bookshelves").split(",") if t.strip() and t.strip().lower() not in exclusive]
            owned = to_int(g(row, "Owned Copies")) or 0
            rating = from_five(g(row, "My Rating"))
        else:
            tags = [t.strip() for t in g(row, "Tags").split(",") if t.strip()]
            owned = 1 if g(row, "Owned?").lower() in ("yes", "true", "1") else 0
            rating = from_five(g(row, "Star Rating"))
        if shelf == "read":
            m_year = re.search(r"(?:Leído en|Read in) ((?:19|20)\d{2})", notes)
            notes_year = m_year.group(1) if m_year else ""
            notes = re.sub(r"(?:Leído en|Read in) (?:19|20)\d{2}\.\s*", "", notes).strip(" ·")  # our own export puts the year here
            date_read = parse_date(g(row, "Date Read", "Last Date Read", "Dates Read"))
            books.append({"title": title, "author": author, "rating": rating, "type": "BOOK",
                          "year": date_read[:4] or year_of(g(row, "Dates Read")) or notes_year, "date_read": date_read,
                          "isbn": clean_isbn(g(row, "ISBN13", "ISBN", "ISBN/UID")),
                          "pub_year": g(row, "Original Publication Year", "Year Published"),
                          "genre": ", ".join(tags), "notes": notes, "language": "", "form": ""})
        elif shelf:  # to-read, currently-reading, paused, did-not-finish (or a custom exclusive shelf: Por leer)
            to_read.append({"title": title, "author": author, "flag": "si" if owned else "", "notes": notes,
                            "shelf": parse_shelf(shelf), "pages": g(row, "Number of Pages", "Pages"),
                            "page": g(row, "Current Page")})
    return books, to_read, source


def parse_sheets(sheets):
    books, to_read, skipped_sheets = [], [], []
    for title, rows in sheets:
        if str(title).startswith("_"):  # hidden sheets of a backup (raw data), see add_raw_sheets
            continue
        rows = [r for r in rows if any(cell_text(v) for v in r)]
        if not rows:
            continue
        social = parse_social(rows)
        if social:
            books += social[0]
            to_read += social[1]
            parse_sheets.source = social[2]
            continue
        sheet_plain = _plain(title)
        sheet_is_to_read = any(k in sheet_plain for k in ("porleer", "toread", "proximos", "pendiente"))
        hmap = None
        in_to_read = sheet_is_to_read
        to_read_cols = None
        found = False
        for r in rows:
            first = _plain(r[0]) if r else ""
            # A "Próximos títulos" line starts a to-read list (title, author, flag)
            if first.startswith("proximos") or first in ("porleer", "toread", "pendientes"):
                in_to_read, hmap = True, None
                continue
            hm = header_map(r)
            if hm:
                hmap = hm
                if in_to_read:
                    to_read_cols = hm
                continue
            vals = [cell_text(v) for v in r] + [""] * 12
            if in_to_read:
                c = to_read_cols or {"title": 0, "author": 1, "flag": 2, "notes": 3}
                t = vals[c.get("title", 0)]
                if t:
                    to_read.append(dict({k: vals[c[k]] if k in c else "" for k in ("author", "flag", "notes", "shelf",
                                                                                      "page", "pages")}, title=t))
                    found = True
                continue
            if hmap:
                b = {f: vals[i] for f, i in hmap.items()}
                if not b.get("title"):
                    continue
                b["rating"] = parse_rating(b.get("rating"))
                books.append(b)
                found = True
            elif looks_like_original(r):
                typ = vals[5].upper() or "BOOK"
                books.append({"author": vals[0], "title": vals[1], "language": vals[2].upper(),
                              "rating": parse_rating(vals[3]) or parse_rating(vals[4]), "type": typ,
                              "form": vals[6], "genre": vals[7], "year": vals[8] if typ != "COMIC" or vals[8].isdigit() else "",
                              "notes": ""})
                found = True
        if not found and not any(k in sheet_plain for k in ("leyenda", "legend")):
            skipped_sheets.append(title)
    return books, to_read, skipped_sheets


def import_preview(name, data):
    parse_sheets.source = ""
    books, to_read, skipped = parse_sheets(read_upload(name, data))
    return dedupe_preview(books, to_read, skipped, parse_sheets.source)


def dedupe_preview(books, to_read, skipped=(), source=""):
    have = {norm_key(b["title"], b["author"]) for b in read_csv("books")}
    have_tr = {norm_key(b["title"], b["author"]) for b in read_csv("to_read")}
    new_b, dup_b, new_t, dup_t = [], 0, [], 0
    for b in books:
        k = norm_key(b["title"], b["author"])
        if k in have:
            dup_b += 1
            continue
        have.add(k)
        new_b.append(b)
    for t in to_read:
        k = norm_key(t["title"], t["author"])
        if k in have_tr or k in have:
            dup_t += 1
            continue
        have_tr.add(k)
        new_t.append(t)
    return {"books": new_b, "books_dup": dup_b, "to_read": new_t, "to_read_dup": dup_t, "skipped_sheets": list(skipped),
            "source": source}


# ---------- Excel export / backups ----------
EXPORT_COLS = [("author", "Autor", 28), ("title", "Título", 44), ("language", "Idioma", 8), ("stars", "Estrellas", 11),
               ("rating", "Puntuación", 11), ("type", "Formato", 14), ("form", "Tipo de obra", 16), ("genre", "Género", 30),
               ("year", "Año", 8), ("notes", "Notas", 40), ("date_read", "Fecha leído", 12), ("isbn", "ISBN", 16),
               ("pub_year", "Año publicación", 10)]


TO_READ_HEADERS = ["Título", "Autor", "Lo tengo", "Notas", "Añadido", "Estantería", "Página", "Páginas"]
EXPORT_EN = {"author": "Author", "title": "Title", "language": "Language", "stars": "Stars", "rating": "Rating", "type": "Format",
             "form": "Work type", "genre": "Genre", "year": "Year", "notes": "Notes", "date_read": "Date read", "isbn": "ISBN",
             "pub_year": "Year published"}
TO_READ_HEADERS_EN = ["Title", "Author", "Owned", "Notes", "Added", "Shelf", "Page", "Pages"]
OWNED_LABEL_EN = {"fisico": "Physical", "digital": "Digital", "ambos": "Physical and digital", "si": "Yes"}


def col_label(key, label):
    return EXPORT_EN.get(key, label) if lang() == "en" else label


def to_read_headers():
    return TO_READ_HEADERS_EN if lang() == "en" else TO_READ_HEADERS


def book_out(b, for_excel=True):
    r = to_int(b.get("rating"), 1, 10)
    out = []
    fmts = {f["id"]: f for f in load_settings()["formats"]}
    for key, _, _ in EXPORT_COLS:
        if key == "type":
            f = fmts.get(cell_text(b.get("type")) or "BOOK")
            out.append(format_name(f, lang() == "en") if f else cell_text(b.get("type")))
        elif key == "stars":
            out.append("*" * r if r else "")
        elif key in ("rating", "year", "pub_year"):
            v = to_int(b.get(key)) if cell_text(b.get(key)) else None
            out.append(v if for_excel else ("" if v is None else v))
        else:
            out.append(cell_text(b.get(key)))
    return out


def to_read_out(t):
    en = lang() == "en"
    labels = OWNED_LABEL_EN if en else OWNED_LABEL
    num = lambda v: to_int(v) if cell_text(v) else ""
    return [t["title"], t["author"], labels.get(t.get("owned") or parse_owned(t.get("flag")), ""), t["notes"], t["added"],
            (SHELF_LABEL_EN if en else SHELF_LABEL).get(t.get("shelf") or "", ""), num(t.get("page")), num(t.get("pages"))]


def make_workbook(books=None, title=None, only_to_read=False):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    all_books = read_csv("books")
    books = all_books if books is None else books
    settings = load_settings()
    wb = Workbook()
    wb.remove(wb.active)
    bold = Font(bold=True)
    fill = PatternFill("solid", fgColor="DDE8F7")

    def book_sheet(name, rows):
        ws = wb.create_sheet(name)
        ws.append([col_label(k, h) for k, h, _ in EXPORT_COLS])
        for c in ws[1]:
            c.font, c.fill = bold, fill
        for b in rows:
            ws.append(book_out(b))
        for i, (_, _, w) in enumerate(EXPORT_COLS):
            ws.column_dimensions[chr(65 + i)].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    if not only_to_read:
        en = lang() == "en"
        book_sheet(title or ("Books" if en else "Libros"), books)
        if books is all_books:
            book_sheet("Top", [b for b in all_books if to_int(b.get("rating")) == settings["max_stars"]])
    ws = wb.create_sheet("To read" if lang() == "en" else "Por leer")
    ws.append(to_read_headers())
    for c in ws[1]:
        c.font, c.fill = bold, fill
    for t in read_csv("to_read"):
        ws.append(to_read_out(t))
    for col, w in zip("ABCDEFGH", (44, 28, 16, 40, 12, 14, 9, 9)):
        ws.column_dimensions[col].width = w
    if not only_to_read:
        ws = wb.create_sheet("Legend" if lang() == "en" else "Leyenda")
        for n in range(settings["max_stars"], 0, -1):
            ws.append(["*" * n, n, settings["legend"].get(str(n), "")])
        ws.column_dimensions["A"].width = 10
        ws.column_dimensions["C"].width = 44
    return wb


GOODREADS_COLS = ["Book Id", "Title", "Author", "Author l-f", "Additional Authors", "ISBN", "ISBN13", "My Rating",
                  "Average Rating", "Publisher", "Binding", "Number of Pages", "Year Published", "Original Publication Year",
                  "Date Read", "Date Added", "Bookshelves", "Bookshelves with positions", "Exclusive Shelf", "My Review",
                  "Spoiler", "Private Notes", "Read Count", "Owned Copies"]


def make_goodreads_csv(path, books, include_to_read=True, approx_dates=False):
    """Goodreads library-export format. Goodreads, StoryGraph and Hardcover can all import it."""
    def author_lf(a):
        parts = a.split()
        return f"{parts[-1]}, {' '.join(parts[:-1])}" if len(parts) > 1 else a
    today = datetime.now().strftime("%Y/%m/%d")
    with open(path, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, GOODREADS_COLS)
        w.writeheader()
        for b in books:
            author = "" if b["author"].startswith("*") else b["author"]
            year = cell_text(b.get("year"))
            notes = b.get("notes", "")
            date_read = (b.get("date_read") or "").replace("-", "/") or (f"{year}/12/31" if year and approx_dates else "")
            if year and not date_read:
                notes = ((f"Read in {year}. " if lang() == "en" else f"Leído en {year}. ") + notes).strip()
            isbn = b.get("isbn") or ""
            w.writerow({"Title": b["title"], "Author": author, "Author l-f": author_lf(author),
                        "ISBN": f'="{isbn}"' if len(isbn) == 10 else "", "ISBN13": f'="{isbn}"' if len(isbn) == 13 else "",
                        "Original Publication Year": b.get("pub_year", ""),
                        "My Rating": to_five(b.get("rating")), "Date Read": date_read,
                        "Date Added": today, "Bookshelves": "read", "Exclusive Shelf": "read",
                        "Private Notes": notes, "Read Count": 1, "Owned Copies": 0})
        if include_to_read:
            for t in read_csv("to_read"):
                shelf = SHELF_TO_SOCIAL.get(t.get("shelf") or "", "to-read")
                w.writerow({"Title": t["title"], "Author": t["author"], "Author l-f": author_lf(t["author"]),
                            "My Rating": 0, "Date Added": (t.get("added") or "").replace("-", "/") or today,
                            "Bookshelves": shelf, "Exclusive Shelf": shelf, "Private Notes": t.get("notes", ""),
                            "Number of Pages": t.get("pages") or "",
                            "Read Count": 0, "Owned Copies": 1 if t.get("owned") else 0})


def make_export(ids=None, label=None, fmt="xlsx", what="books", sep=";", approx_dates=False):
    """fmt: xlsx | csv | goodreads. what: books | to_read. ids: only these books (filtered list)."""
    if fmt == "goodreads":
        books = read_csv("books")
        if ids is not None:
            idset = {str(i) for i in ids}
            books = [b for b in books if b["id"] in idset]
        os.makedirs(EXPORT_DIR, exist_ok=True)
        base = "Reading Log" if lang() == "en" else "Libros Leidos"
        path = os.path.join(EXPORT_DIR, f"{base} {datetime.now():%Y-%m-%d %H%M} - Goodreads StoryGraph Hardcover.csv")
        make_goodreads_csv(path, books if what == "books" else [], include_to_read=ids is None or what == "to_read",
                           approx_dates=approx_dates)
        return path
    books = None
    if what == "books" and ids is not None:
        idset = {str(i) for i in ids}
        books = [b for b in read_csv("books") if b["id"] in idset]
    os.makedirs(EXPORT_DIR, exist_ok=True)
    name = ("Reading Log" if what == "books" else "Reading Log - To read") if lang() == "en" else \
        ("Libros Leidos" if what == "books" else "Libros Leidos - Por leer")
    safe = re.sub(r"[^\w ,.-]+", "", label or "")[:60].strip() if what == "books" else ""
    suffix = f" - {safe}" if safe else ""
    path = os.path.join(EXPORT_DIR, f"{name} {datetime.now():%Y-%m-%d %H%M}{suffix}.{'csv' if fmt == 'csv' else 'xlsx'}")
    if fmt == "csv":
        sep = sep if sep in (";", ",", "\t") else ";"
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=sep)
            if what == "to_read":
                w.writerow(to_read_headers())
                w.writerows(to_read_out(t) for t in read_csv("to_read"))
            else:
                w.writerow([col_label(k, h) for k, h, _ in EXPORT_COLS])
                w.writerows(book_out(b, False) for b in (read_csv("books") if books is None else books))
    else:
        wb = make_workbook(books, ("Books (filtered)" if lang() == "en" else "Libros (filtro)") if books is not None else None,
                           only_to_read=what == "to_read")
        wb.save(path)
    return path


# ---------- backup folders (Google Drive, OneDrive, Dropbox, USB…) ----------
def detect_cloud_roots():
    """Folders of sync apps installed on this computer: [{name, path}] (the path where backups would go)."""
    home = os.path.expanduser("~")
    found = []
    if IS_WIN:
        for letter in "GHIJKLMNOPQRSTUVWXYZDEF":
            for n in ("Mi unidad", "My Drive"):
                d = os.path.join(letter + ":" + os.sep, n)
                if os.path.isdir(d):
                    found.append(("Google Drive", d))
        for env in ("OneDriveConsumer", "OneDrive", "OneDriveCommercial"):
            d = os.environ.get(env)
            if d and os.path.isdir(d):
                found.append(("OneDrive", d))
    if IS_MAC:  # macOS 12+: ~/Library/CloudStorage/GoogleDrive-<mail>/My Drive, OneDrive-<name>, Dropbox
        cs = os.path.join(home, "Library", "CloudStorage")
        try:
            for e in sorted(os.listdir(cs)):
                full = os.path.join(cs, e)
                if e.startswith("GoogleDrive"):
                    for n in ("My Drive", "Mi unidad"):
                        if os.path.isdir(os.path.join(full, n)):
                            found.append(("Google Drive", os.path.join(full, n)))
                elif e.startswith("OneDrive"):
                    found.append(("OneDrive", full))
                elif e.startswith("Dropbox"):
                    found.append(("Dropbox", full))
                elif e.startswith("Box"):
                    found.append(("Box", full))
        except OSError:
            pass
        icloud = os.path.join(home, "Library", "Mobile Documents", "com~apple~CloudDocs")
        if os.path.isdir(icloud):
            found.append(("iCloud Drive", icloud))
    # Dropbox writes its real folder in info.json (Windows: %LOCALAPPDATA%, macOS/Linux: ~/.dropbox)
    for info in (os.path.join(os.environ.get("LOCALAPPDATA", ""), "Dropbox", "info.json"),
                 os.path.join(home, ".dropbox", "info.json")):
        try:
            with open(info, encoding="utf-8") as f:
                for v in json.load(f).values():
                    if isinstance(v, dict) and os.path.isdir(v.get("path", "")):
                        found.append(("Dropbox", v["path"]))
        except (OSError, ValueError):
            pass
    for name, d in (("Dropbox", "Dropbox"), ("iCloud Drive", "iCloudDrive"), ("OneDrive", "OneDrive"),
                    ("Google Drive", "Google Drive"), ("Google Drive", "GoogleDrive"), ("Nextcloud", "Nextcloud"),
                    ("pCloud", "pCloudDrive"), ("MEGA", "MEGA")):
        d = os.path.join(home, d)
        if os.path.isdir(d):
            found.append((name, d))
    out, seen = [], set()
    for name, d in found:
        p = os.path.join(d, "Libros backups")
        if os.path.normcase(os.path.realpath(p)) not in seen:
            seen.add(os.path.normcase(os.path.realpath(p)))
            out.append({"name": name, "path": p})
    return out


def backup_folders():
    """Extra folders where every backup is copied (chosen by the user in Settings; none at first)."""
    s = load_settings()
    return [p for p in s.get("backup_folders") or [] if isinstance(p, str) and p.strip()]


def folder_status():
    out = []
    for p in backup_folders():
        parent = os.path.dirname(p.rstrip("\\/"))
        files = []
        if os.path.isdir(p):
            files = sorted(f for f in os.listdir(p) if f.startswith("libros-backup-") and f.endswith(".xlsx"))
        m = re.match(r"libros-backup-(\d{4}-\d{2}-\d{2})_(\d{2})(\d{2})", files[-1]) if files else None
        out.append({"path": p, "ok": os.path.isdir(p) or os.path.isdir(parent), "last": f"{m.group(1)} {m.group(2)}:{m.group(3)}" if m else ""})
    return out


def prune(folder, prefix, keep):
    files = sorted(f for f in os.listdir(folder) if f.startswith(prefix) and f.endswith(".xlsx"))
    for old in files[:-keep]:
        try:
            os.remove(os.path.join(folder, old))
        except OSError:
            pass


# A backup is a normal Excel file (sheets Libros, Top, Por leer, Leyenda) plus two hidden sheets with every column of the
# CSV files exactly as they are (ids, covers, shelves…), so restoring it gives back the library as it was.
BACKUP_NAME = re.compile(r"libros-backup-\d{4}-\d{2}-\d{2}_\d{6}\.xlsx")
RAW_SHEETS = {"books": "_books", "to_read": "_to_read"}


def add_raw_sheets(wb):
    for key, sheet in RAW_SHEETS.items():
        ws = wb.create_sheet(sheet)
        cols = FILES[key][1]
        ws.append(cols)
        for i, r in enumerate(read_csv(key), start=2):
            for j, c in enumerate(cols, start=1):
                v = r.get(c) or ""
                cell = ws.cell(row=i, column=j, value=v)
                if isinstance(v, str) and v[:1] in ("=", "+", "-", "@"):
                    cell.data_type = "s"   # text, never a formula
        ws.sheet_state = "hidden"


def backup_list():
    out = []
    if os.path.isdir(XLSX_BACKUP_DIR):
        for f in sorted(os.listdir(XLSX_BACKUP_DIR), reverse=True):
            if BACKUP_NAME.fullmatch(f):
                m = re.match(r"libros-backup-(\d{4}-\d{2}-\d{2})_(\d{2})(\d{2})", f)
                out.append({"name": f, "date": f"{m.group(1)} {m.group(2)}:{m.group(3)}",
                            "size": os.path.getsize(os.path.join(XLSX_BACKUP_DIR, f))})
    return out


def read_backup(name=None, data=None):
    """(books, to_read, full) from a backup in backups/ (by file name) or from an uploaded .xlsx.
    full = it has the hidden raw sheets (everything comes back); otherwise the visible sheets are read like an import."""
    if name is not None:
        if not isinstance(name, str) or not BACKUP_NAME.fullmatch(name):
            raise ValueError("Copia desconocida")
        path = os.path.join(XLSX_BACKUP_DIR, name)
        if not os.path.isfile(path):
            raise ValueError("Esa copia ya no existe")
        with open(path, "rb") as f:
            data = f.read()
    from openpyxl import load_workbook
    try:
        wb = load_workbook(io.BytesIO(data or b""), data_only=True, read_only=True)
    except Exception:
        raise ValueError("No es un archivo de Excel válido")
    if all(sh in wb.sheetnames for sh in RAW_SHEETS.values()):
        res = {}
        for key, sheet in RAW_SHEETS.items():
            rows = [[cell_text(v) for v in r] for r in wb[sheet].iter_rows(values_only=True)]
            head = rows[0] if rows else []
            cols = FILES[key][1]
            res[key] = [{c: (r[head.index(c)] if c in head and head.index(c) < len(r) else "") for c in cols}
                        for r in rows[1:] if any(r)]
        return res["books"], res["to_read"], True
    # older backups and other exports: the "Top" sheet repeats books, so it is left out and duplicates dropped
    parse_sheets.source = ""
    sheets = [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)]) for ws in wb.worksheets if ws.title != "Top"]
    books, to_read, _ = parse_sheets(sheets)
    seen, uniq = set(), []
    for b in books:
        k = norm_key(b.get("title", ""), b.get("author", ""))
        if k not in seen:
            seen.add(k)
            uniq.append(dict(b, id=""))
    today = datetime.now().strftime("%Y-%m-%d")
    return uniq, [dict(t, id="", added=t.get("added") or today) for t in to_read], False


def backup_preview(books, to_read, full):
    cur_b, cur_t = read_csv("books"), read_csv("to_read")
    keys = {norm_key(b.get("title", ""), b.get("author", "")) for b in books}
    have = {norm_key(b["title"], b["author"]) for b in cur_b}
    lost = [b["title"] for b in cur_b if norm_key(b["title"], b["author"]) not in keys]
    return {"books": len(books), "to_read": len(to_read), "full": full, "current_books": len(cur_b),
            "current_to_read": len(cur_t), "lost": len(lost), "lost_titles": lost[:6], "gained": len(keys - have)}


def make_backup():
    """Excel backup in backups/ + a copy in every backup folder. Returns (path, copied_to, failed)."""
    os.makedirs(XLSX_BACKUP_DIR, exist_ok=True)
    path = os.path.join(XLSX_BACKUP_DIR, f"libros-backup-{datetime.now():%Y-%m-%d_%H%M%S}.xlsx")
    if os.path.exists(path):  # two backups in the same second (e.g. the safety copy right before a restore)
        time.sleep(1.05)
        path = os.path.join(XLSX_BACKUP_DIR, f"libros-backup-{datetime.now():%Y-%m-%d_%H%M%S}.xlsx")
    wb = make_workbook()
    add_raw_sheets(wb)
    wb.save(path)
    prune(XLSX_BACKUP_DIR, "libros-backup-", XLSX_BACKUP_KEEP)
    copied, failed = [], []
    for folder in backup_folders():
        try:
            os.makedirs(folder, exist_ok=True)
            shutil.copy2(path, os.path.join(folder, os.path.basename(path)))
            prune(folder, "libros-backup-", XLSX_BACKUP_KEEP)
            copied.append(folder)
        except OSError:
            failed.append(folder)
    return path, copied, failed


def pick_folder():
    """Native "choose folder" dialog. Returns the path or "" (cancelled). Runs outside the server thread."""
    title = "Elige la carpeta para los backups"
    if IS_MAC:
        res = subprocess.run(["osascript", "-e", f'POSIX path of (choose folder with prompt "{title}")'],
                             capture_output=True, text=True, timeout=600)
        return res.stdout.strip().rstrip("/") if res.returncode == 0 else ""
    if not IS_WIN:
        for cmd in (["zenity", "--file-selection", "--directory", f"--title={title}"],
                    ["kdialog", "--getexistingdirectory", os.path.expanduser("~"), "--title", title]):
            if shutil.which(cmd[0]):
                res = subprocess.run(cmd, capture_output=True, text=True, timeout=600)
                return res.stdout.strip() if res.returncode == 0 else ""
    # Windows (and Linux without zenity/kdialog): tkinter, in a child process of this same program
    import tempfile
    fd, out = tempfile.mkstemp(suffix=".txt")
    os.close(fd)
    if FROZEN:
        cmd = [sys.executable, f"--pick-folder={out}"]
    else:
        exe = sys.executable.replace("pythonw.exe", "python.exe")
        cmd = [exe, os.path.abspath(__file__), f"--pick-folder={out}"]
    try:
        subprocess.run(cmd, timeout=600, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        with open(out, encoding="utf-8") as f:
            path = f.read().strip()
    finally:
        try:
            os.remove(out)
        except OSError:
            pass
    return os.path.normpath(path) if path else ""


def pick_folder_child(out):
    """Body of the --pick-folder child process."""
    import tkinter
    from tkinter import filedialog
    root = tkinter.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    path = filedialog.askdirectory(title="Elige la carpeta para los backups") or ""
    with open(out, "w", encoding="utf-8") as f:
        f.write(path)


def last_backup():
    if not os.path.isdir(XLSX_BACKUP_DIR):
        return None
    files = sorted(f for f in os.listdir(XLSX_BACKUP_DIR) if f.startswith("libros-backup-") and f.endswith(".xlsx"))
    if not files:
        return None
    m = re.match(r"libros-backup-(\d{4}-\d{2}-\d{2})_(\d{2})(\d{2})", files[-1])
    return f"{m.group(1)} {m.group(2)}:{m.group(3)}" if m else files[-1]


def backup_if_due():
    try:
        days = float(load_settings().get("backup_days") or 0)
    except (TypeError, ValueError):
        days = 7
    if days <= 0 or not read_csv("books"):
        return
    lb = last_backup()
    if lb:
        try:
            age = (datetime.now() - datetime.strptime(lb, "%Y-%m-%d %H:%M")).total_seconds() / 86400
        except ValueError:
            age = days
        if age < days:
            return
    try:
        make_backup()
    except Exception:  # never break the app because of a backup
        pass


# ---------- Open Library (openlibrary.org): free book data and covers, no key needed ----------
OL_SEARCH = "https://openlibrary.org/search.json"
OL_FIELDS = "key,title,author_name,first_publish_year,isbn,cover_i,language,number_of_pages_median"
COVER_DIR = os.path.join(ROOT, "covers")
ol_last_call = [0.0]
ol_job = {"running": False}


def ol_get(params):
    """One Open Library search (max ~1 per second, as they ask)."""
    from urllib.parse import urlencode
    wait = 1.0 - (time.time() - ol_last_call[0])
    if wait > 0:
        time.sleep(wait)
    ol_last_call[0] = time.time()
    st, res = hc_http(OL_SEARCH + "?" + urlencode(dict(params, fields=OL_FIELDS)),
                      headers={"User-Agent": f"LibrosLeidos/{VERSION} (https://github.com/julian-c-dev/reading-log)"})
    if st != 200:
        raise OSError(f"Open Library respondió {st}")
    return res.get("docs") or []


def pick_isbn(isbns, lang=""):
    isbns = [clean_isbn(i) for i in isbns or []]
    isbns = [i for i in isbns if i]
    return next((i for i in isbns if len(i) == 13), isbns[0] if isbns else "")


def ol_doc(d):
    """One Open Library result, reduced to plain, checked values (text, numbers): nothing else reaches the page."""
    names = [cell_text(a)[:120] for a in (d.get("author_name") or [])[:2] if isinstance(a, str)]
    key = cell_text(d.get("key"))
    return {"title": cell_text(d.get("title"))[:300], "author": " y ".join(names),
            "pub_year": to_int(d.get("first_publish_year"), -3000, 3000) or "", "isbn": pick_isbn(d.get("isbn") if isinstance(d.get("isbn"), list) else []),
            "cover": to_int(d.get("cover_i"), 1) or "", "pages": to_int(d.get("number_of_pages_median"), 1, 100000) or "",
            "key": key if re.fullmatch(r"/works/OL\d+W", key) else ""}


def ol_lookup(q, limit=8):
    q = cell_text(q)
    if clean_isbn(q):
        docs = ol_get({"isbn": clean_isbn(q), "limit": limit})
    else:
        docs = ol_get({"q": q, "limit": limit})
    return [ol_doc(d) for d in docs]


def titles_match(want, got):
    """Normalised titles (norm_key). Equal, or one is the other plus a subtitle ("Dune: la novela").
    Never when the extra part has a number: "Juego de tronos" is not "Juego de tronos 4"."""
    if not want or not got:
        return False
    if want == got:
        return True
    longer, shorter = (got, want) if len(got) > len(want) else (want, got)
    if len(shorter) <= 3 or not longer.startswith(shorter):
        return False
    return not re.search(r"\d", longer[len(shorter):])


def ol_match(title, author):
    """Confident Open Library match for a book of the library, or None."""
    clean_author = "" if author.startswith("*") else author
    params = {"title": title, "limit": 5}
    if clean_author:
        params["author"] = clean_author.split(" y ")[0]
    want_t = norm_key(title, "").strip("|")
    surname = norm_key(clean_author.split(" y ")[0].split()[-1] if clean_author else "", "").strip("|")
    for d in ol_get(params):
        got_t = norm_key(d.get("title", ""), "").strip("|")
        names = norm_key(" ".join(d.get("author_name") or []), "").strip("|")
        title_ok = titles_match(want_t, got_t)
        if title_ok and (not surname or surname in names):
            return ol_doc(d)
    if not surname:
        return None
    # Translated titles ("El guardián entre el centeno"): free search; the top result must be by the same author
    docs = ol_get({"q": f"{title} {clean_author.split(' y ')[0]}", "limit": 3})
    for d in docs[:1]:
        extra_digits = set(re.findall(r"\d+", d.get("title", ""))) - set(re.findall(r"\d+", title))
        if surname in norm_key(" ".join(d.get("author_name") or []), "").strip("|") and not extra_digits:
            return ol_doc(d)
    return None


def ol_enrich(only_missing=True):
    """Background job: fill ISBN, publication year and cover for the library from Open Library."""
    st = ol_job
    found = {}
    try:
        books = [b for b in read_csv("books")
                 if not only_missing or not (b.get("isbn") and b.get("cover") and b.get("pub_year"))]
        st.update(total=len(books))
        for b in books:
            if st.get("cancel"):
                break
            st["done"] += 1
            st["current"] = b["title"]
            try:
                d = ol_match(b["title"], b["author"])
            except OSError as e:
                st["errors"].append(f"{b['title']}: {e}")
                continue
            if not d:
                st["not_found"].append(f"{b['title']} — {b['author']}")
                continue
            found[b["id"]] = d
            st["matched"] += 1
            if len(found) % 20 == 0:  # save as we go, so nothing is lost if the app is closed
                ol_apply(found)
                found = {}
    except Exception as e:
        st["errors"].append(str(e))
    finally:
        ol_apply(found)
        st["running"] = False
        threading.Thread(target=prefetch_covers, daemon=True).start()
        st["finished_at"] = datetime.now().strftime("%H:%M")


def ol_apply(found):
    """Write Open Library data into books that are still missing it (re-reads the file: the user may have edited)."""
    if not found:
        return
    with save_lock:
        books = read_csv("books")
        for b in books:
            d = found.get(b["id"])
            if d:
                for k in ("isbn", "pub_year", "cover"):
                    if not cell_text(b.get(k)) and d.get(k):
                        b[k] = d[k]
        write_csv("books", clean("books", books))


USER_COVER_DIR = os.path.join(ROOT, "covers", "own")
IMAGE_TYPES = {b"\xff\xd8\xff": (".jpg", "image/jpeg"), b"\x89PNG": (".png", "image/png"),
               b"RIFF": (".webp", "image/webp"), b"GIF8": (".gif", "image/gif")}


def image_type(data):
    for magic, t in IMAGE_TYPES.items():
        if data.startswith(magic) and (magic != b"RIFF" or data[8:12] == b"WEBP"):
            return t
    return None


def save_user_cover(data):
    """Store an image the user chose as a cover. Returns its id ("u" + hash)."""
    import hashlib
    t = image_type(data)
    if not t:
        raise ValueError("Formato de imagen no válido (usa JPG, PNG, WEBP o GIF).")
    if len(data) > 8 * 1024 * 1024:
        raise ValueError("La imagen es demasiado grande (máximo 8 MB).")
    h = hashlib.sha1(data).hexdigest()[:20]
    os.makedirs(USER_COVER_DIR, exist_ok=True)
    path = os.path.join(USER_COVER_DIR, h + t[0])
    if not os.path.exists(path):
        with open(path, "wb") as f:
            f.write(data)
    return "u" + h


def user_cover_path(cid):
    h = cid[1:]
    for ext, _ in IMAGE_TYPES.values():
        path = os.path.join(USER_COVER_DIR, h + ext)
        if os.path.exists(path):
            return path
    return None


prefetch_running = [False]


def prefetch_covers():
    """Background: download the small, medium and large Open Library covers so they show at once (and offline)."""
    if prefetch_running[0]:
        return
    prefetch_running[0] = True
    try:
        for b in read_csv("books"):
            cid = to_int(b.get("cover"), 1)
            if not cid:
                continue
            for size in ("S", "M", "L"):  # L: the large view opens at once
                if not os.path.exists(os.path.join(COVER_DIR, f"{cid}-{size}.jpg")):
                    cover_path(cid, size)
                    time.sleep(0.3)
    finally:
        prefetch_running[0] = False


def cover_path(cover_id, size):
    """Local copy of an Open Library cover (downloaded once), or the user's own image. Returns the path or None."""
    from urllib.request import Request, urlopen
    if re.fullmatch(r"u[0-9a-f]{12,40}", str(cover_id)):
        return user_cover_path(cover_id)
    cid = to_int(cover_id, 1)
    size = size if size in ("S", "M", "L") else "M"
    if not cid:
        return None
    path = os.path.join(COVER_DIR, f"{cid}-{size}.jpg")
    if os.path.exists(path):
        return path
    try:
        os.makedirs(COVER_DIR, exist_ok=True)
        req = Request(f"https://covers.openlibrary.org/b/id/{cid}-{size}.jpg?default=false",
                      headers={"User-Agent": f"LibrosLeidos/{VERSION}"})
        with urlopen(req, timeout=20) as r:
            data = read_limited(r, 5 * 1024 * 1024)
        if len(data) < 200 or image_type(data) is None:  # only real images are kept
            return None
        with open(path + ".tmp", "wb") as f:
            f.write(data)
        os.replace(path + ".tmp", path)
        return path
    except Exception:
        return None


# ---------- Hardcover (hardcover.app) ----------
# OAuth "native app" flow with PKCE (https://docs.hardcover.app/api/oauth/getting-started-device/).
# HARDCOVER_CLIENT_ID is the public id of the developer app registered on Hardcover (type "Mobile, desktop, or CLI",
# redirect URI http://127.0.0.1/hardcover/callback). It is public by design (no secret). Settings can override it.
HARDCOVER_CLIENT_ID = ""
HC_AUTHORIZE = "https://hardcover.app/oauth2/authorize"
HC_TOKEN = "https://api.hardcover.app/oauth2/token"
HC_REVOKE = "https://api.hardcover.app/oauth2/revoke"
HC_GRAPHQL = "https://api.hardcover.app/v1/graphql"
HC_ISSUER = "https://api.hardcover.app"
HC_SCOPES = "read:me read:library write:library read:catalog:search"
HC_FILE = os.path.join(ROOT, "hardcover.json")   # tokens (never shown in the page, never in backups)
hc_pending = {}      # state -> code_verifier while the user is on hardcover.app
hc_lock = threading.Lock()
hc_push_state = {"running": False}
hc_last_call = [0.0]


def hc_client_id():
    return (load_settings().get("hardcover_client_id") or HARDCOVER_CLIENT_ID).strip()


def hc_tokens():
    try:
        with open(HC_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def hc_save_tokens(t):
    with open(HC_FILE, "w", encoding="utf-8") as f:
        json.dump(t, f)
    try:
        os.chmod(HC_FILE, 0o600)
    except OSError:
        pass


def hc_http(url, data=None, headers=None, form=False):
    from urllib.request import Request, urlopen
    from urllib.error import HTTPError
    from urllib.parse import urlencode
    h = {"User-Agent": f"LibrosLeidos/{VERSION} (desktop app)", "Accept": "application/json"}
    h.update(headers or {})
    body = None
    if data is not None:
        if form:
            body = urlencode(data).encode()
            h["Content-Type"] = "application/x-www-form-urlencoded"
        else:
            body = json.dumps(data).encode()
            h["Content-Type"] = "application/json"
    try:
        with urlopen(Request(url, data=body, headers=h), timeout=40) as r:
            res = json.loads(read_limited(r) or b"{}")
            return r.status, res if isinstance(res, dict) else {}
    except HTTPError as e:
        try:
            res = json.loads(read_limited(e) or b"{}")
            return e.code, res if isinstance(res, dict) else {}
        except ValueError:
            return e.code, {}


def hc_login_url(port):
    import base64 as b64
    import hashlib
    import secrets
    from urllib.parse import urlencode
    state, verifier = secrets.token_urlsafe(24), secrets.token_urlsafe(48)
    challenge = b64.urlsafe_b64encode(hashlib.sha256(verifier.encode()).digest()).rstrip(b"=").decode()
    hc_pending[state] = verifier
    return HC_AUTHORIZE + "?" + urlencode({
        "response_type": "code", "client_id": hc_client_id(), "redirect_uri": f"http://127.0.0.1:{port}/hardcover/callback",
        "state": state, "code_challenge": challenge, "code_challenge_method": "S256", "scope": HC_SCOPES})


from html import escape as html_escape


def hc_callback(query, port):
    """Returns (ok, message) after the user comes back from hardcover.app."""
    from urllib.parse import parse_qs
    q = {k: v[0] for k, v in parse_qs(query).items()}
    if q.get("error"):
        return False, f"Hardcover no ha dado permiso ({(q.get('error_description') or q['error'])[:200]})."
    verifier = hc_pending.pop(q.get("state", ""), None)
    if not q.get("code") or not verifier:
        return False, "La respuesta no coincide con la petición. Vuelve a pulsar «Conectar con Hardcover»."
    if q.get("iss") and q["iss"] != HC_ISSUER:
        return False, "La respuesta no viene de Hardcover."
    st, tok = hc_http(HC_TOKEN, {"grant_type": "authorization_code", "code": q["code"], "code_verifier": verifier,
                                 "redirect_uri": f"http://127.0.0.1:{port}/hardcover/callback", "client_id": hc_client_id()},
                      form=True)
    if st != 200 or not tok.get("access_token"):
        return False, f"No se pudo completar la conexión ({tok.get('error_description') or tok.get('error') or st})."
    hc_save_tokens({"access_token": tok["access_token"], "refresh_token": tok.get("refresh_token", ""),
                    "connected_at": datetime.now().strftime("%Y-%m-%d %H:%M")})
    try:
        me = hc_me()
        t = hc_tokens()
        t.update({"user_id": me["id"], "username": me.get("username", "")})
        hc_save_tokens(t)
    except Exception:
        pass
    return True, "¡Conectado con Hardcover! Ya puedes cerrar esta pestaña y volver a Libros Leídos."


def hc_refresh():
    t = hc_tokens()
    if not t.get("refresh_token"):
        return False
    st, tok = hc_http(HC_TOKEN, {"grant_type": "refresh_token", "refresh_token": t["refresh_token"],
                                 "client_id": hc_client_id()}, form=True)
    if st != 200 or not tok.get("access_token"):
        return False
    t["access_token"] = tok["access_token"]
    t["refresh_token"] = tok.get("refresh_token", t["refresh_token"])
    hc_save_tokens(t)
    return True


class HardcoverError(Exception):
    pass


def hc_gql(query, variables=None, _retry=True):
    """One GraphQL call, spaced to stay under 60 requests/minute."""
    t = hc_tokens()
    if not t.get("access_token"):
        raise HardcoverError("No estás conectado con Hardcover.")
    wait = 1.05 - (time.time() - hc_last_call[0])
    if wait > 0:
        time.sleep(wait)
    hc_last_call[0] = time.time()
    st, res = hc_http(HC_GRAPHQL, {"query": query, "variables": variables or {}},
                      {"Authorization": f"Bearer {t['access_token']}"})
    if st == 401 and _retry and hc_refresh():
        return hc_gql(query, variables, False)
    if st == 401:
        raise HardcoverError("La conexión con Hardcover ha caducado. Vuelve a conectar.")
    if st == 429:
        time.sleep(30)
        if _retry:
            return hc_gql(query, variables, False)
    if st != 200 or res.get("errors"):
        msg = res.get("errors") or res.get("error_description") or res.get("error") or st
        raise HardcoverError(f"Hardcover respondió con un error: {str(msg)[:300]}")
    return res.get("data") or {}


def hc_me():
    me = hc_gql("query { me { id username } }")["me"]
    return me[0] if isinstance(me, list) else me


def hc_library():
    """All the user's books on Hardcover."""
    t = hc_tokens()
    uid = t.get("user_id") or hc_me()["id"]
    q = """query($uid: Int!, $off: Int!) { user_books(where: {user_id: {_eq: $uid}}, order_by: {id: asc}, limit: 500, offset: $off) {
      book_id status_id rating owned last_read_date first_read_date private_notes
      book { title contributions { author { name } } } } }"""
    out, off = [], 0
    while True:
        page = hc_gql(q, {"uid": uid, "off": off}).get("user_books") or []
        out += page
        if len(page) < 500:
            return out
        off += 500


def hc_author(ub):
    names = [c["author"]["name"] for c in (ub.get("book") or {}).get("contributions") or [] if c.get("author")]
    return " y ".join(names[:2])


def hc_preview():
    books, to_read = [], []
    for ub in hc_library():
        title = (ub.get("book") or {}).get("title") or ""
        if not title:
            continue
        status, author = ub.get("status_id"), hc_author(ub)
        if status == 3:
            books.append({"title": title, "author": author, "rating": from_five(ub.get("rating")), "type": "BOOK",
                          "year": year_of(ub.get("last_read_date"), ub.get("first_read_date")), "genre": "",
                          "date_read": parse_date(ub.get("last_read_date") or ub.get("first_read_date") or ""),
                          "notes": ub.get("private_notes") or "", "language": "", "form": ""})
        elif status in (1, 2, 4, 5):
            to_read.append({"title": title, "author": author, "flag": "si" if ub.get("owned") else "",
                            "notes": ub.get("private_notes") or "",
                            "shelf": {2: "reading", 4: "paused", 5: "dnf"}.get(status, "")})
    return dedupe_preview(books, to_read, source="Hardcover")


def hc_find_book(title, author, isbn=""):
    """Best match in Hardcover's catalogue, or None."""
    if isbn:
        res = hc_gql("""query($q: String!) { search(query: $q, query_type: "Book", per_page: 3, page: 1) { results } }""",
                     {"q": isbn})
        results = (res.get("search") or {}).get("results") or {}
        if isinstance(results, str):
            try:
                results = json.loads(results)
            except ValueError:
                results = {}
        for hit in results.get("hits") or []:
            d = hit.get("document") or {}
            if isbn in [clean_isbn(i) for i in d.get("isbns") or []]:
                return d
    clean_author = "" if author.startswith("*") else author
    res = hc_gql("""query($q: String!) { search(query: $q, query_type: "Book", per_page: 5, page: 1) { results } }""",
                 {"q": f"{title} {clean_author}".strip()})
    results = (res.get("search") or {}).get("results") or {}
    if isinstance(results, str):
        try:
            results = json.loads(results)
        except ValueError:
            results = {}
    want_t = norm_key(title, "").strip("|")
    surname = norm_key(clean_author.split(" y ")[0].split()[-1] if clean_author else "", "").strip("|")
    for hit in results.get("hits") or []:
        d = hit.get("document") or {}
        names = norm_key(" ".join(d.get("author_names") or []), "").strip("|")
        titles = [d.get("title", "")] + list(d.get("alternative_titles") or [])  # translated titles, when Hardcover has them
        title_ok = False
        for tt in titles:
            got_t = norm_key(tt, "").strip("|")
            if titles_match(want_t, got_t):
                title_ok = True
        author_ok = not surname or surname in names
        if title_ok and author_ok:  # only confident matches: better "not found" than the wrong book
            return d
    return None


def hc_push(ids=None, include_to_read=True):
    """Background job: add the library (status Read) and the other shelves (Want to Read, Currently Reading, Paused,
    Did Not Finish) to Hardcover."""
    st = hc_push_state
    try:
        existing = {norm_key((ub.get("book") or {}).get("title", ""), hc_author(ub).split(" y ")[0]) for ub in hc_library()}
        books = read_csv("books")
        if ids is not None:
            books = [b for b in books if b["id"] in {str(i) for i in ids}]
        jobs = [(b, 3) for b in books] + ([(t, HC_STATUS.get(t.get("shelf") or "", 1)) for t in read_csv("to_read")]
                                          if include_to_read else [])
        st.update(total=len(jobs))
        for item, status in jobs:
            if st.get("cancel"):
                break
            st["done"] += 1
            st["current"] = item["title"]
            first_author = item["author"].split(" y ")[0]
            if norm_key(item["title"], first_author) in existing or norm_key(item["title"], item["author"]) in existing:
                st["already"] += 1
                continue
            try:
                d = hc_find_book(item["title"], item["author"], item.get("isbn") or "")
                if not d:
                    st["not_found"].append(f"{item['title']} — {item['author']}")
                    continue
                obj = {"book_id": int(d["id"]), "status_id": status}
                r = to_five(item.get("rating"), halves=True) if status == 3 else 0
                if r:
                    obj["rating"] = r
                if status != 3 and item.get("owned"):
                    obj["owned"] = True
                res = hc_gql("mutation($o: UserBookCreateInput!) { insert_user_book(object: $o) { id error } }", {"o": obj})
                err = (res.get("insert_user_book") or {}).get("error")
                if err:
                    st["errors"].append(f"{item['title']}: {err}")
                else:
                    st["added"].append(f"{item['title']} → {d.get('title')} ({', '.join(d.get('author_names') or [])})")
            except HardcoverError as e:
                st["errors"].append(f"{item['title']}: {e}")
                if "caducado" in str(e) or "No estás conectado" in str(e):
                    break
    except Exception as e:  # report, never crash the server
        st["errors"].append(str(e))
    finally:
        st["running"] = False
        st["finished_at"] = datetime.now().strftime("%H:%M")


def open_path(path):
    """Open a folder (or file) with the system's file manager / default app."""
    if IS_WIN:
        os.startfile(path)
    else:
        subprocess.Popen(["open" if IS_MAC else "xdg-open", path])


def show_in_explorer(path):
    """Show a file selected in Explorer / Finder (Linux: open its folder)."""
    try:
        if IS_WIN:
            subprocess.Popen(["explorer", "/select,", path])
        elif IS_MAC:
            subprocess.Popen(["open", "-R", path])
        else:
            subprocess.Popen(["xdg-open", os.path.dirname(path)])
    except OSError:
        pass


# ---------- HTTP ----------
MAX_BODY = 80 * 1024 * 1024        # biggest request accepted (an Excel to import, a cover image), in bytes
MAX_DOWNLOAD = 10 * 1024 * 1024    # biggest answer read from Open Library / Hardcover
# The page only loads its own files: no outside scripts, styles, fonts or connections, and no other site can frame it.
CSP = ("default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; "
       "font-src 'self'; connect-src 'self'; object-src 'none'; base-uri 'none'; form-action 'self'; frame-ancestors 'none'")


def read_limited(resp, limit=MAX_DOWNLOAD):
    """Read an HTTP answer, refusing anything bigger than `limit` (a broken or hostile server cannot fill the memory)."""
    data = resp.read(limit + 1)
    if len(data) > limit:
        raise OSError("respuesta demasiado grande")
    return data


class Handler(BaseHTTPRequestHandler):
    server_version = "LibrosLeidos"
    sys_version = ""

    def log_message(self, fmt, *args):
        pass

    def end_headers(self):
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("Cross-Origin-Opener-Policy", "same-origin")
        self.send_header("Cross-Origin-Resource-Policy", "same-origin")
        super().end_headers()

    def send(self, code, body, ctype="application/json"):
        data = body if isinstance(body, bytes) else json.dumps(body, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype + "; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        if ctype == "text/html":
            self.send_header("Content-Security-Policy", CSP)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def host_ok(self):
        """Only answer requests addressed to this computer's own address. This blocks "DNS rebinding", where a web page
        makes its own domain point at 127.0.0.1 to read the app's data."""
        host = (self.headers.get("Host") or "").strip().lower()
        if host in (f"127.0.0.1:{PORT}", f"localhost:{PORT}"):
            return True
        self.send(403, {"error": "forbidden"})
        return False

    def do_GET(self):
        if not self.host_ok():
            return
        if self.path in ("/", "/index.html"):
            with open(os.path.join(APP_DIR, "index.html"), "rb") as f:
                return self.send(200, f.read(), "text/html")
        m = re.fullmatch(r"/i18n_([a-z]{2})\.js", self.path)
        if m and m.group(1) in UI_LANGS and m.group(1) != "es":
            with open(os.path.join(APP_DIR, f"i18n_{m.group(1)}.js"), "rb") as f:
                return self.send(200, f.read(), "text/javascript")
        m = re.fullmatch(r"/assets/([a-z0-9-]+\.(woff2|webp))", self.path)
        if m:
            fp = os.path.join(APP_DIR, "assets", m.group(1))
            if os.path.isfile(fp):
                with open(fp, "rb") as f:
                    return self.send(200, f.read(), "font/woff2" if m.group(2) == "woff2" else "image/webp")
        if self.path == "/icon.ico":
            with open(os.path.join(APP_DIR, "icon.ico"), "rb") as f:
                return self.send(200, f.read(), "image/x-icon")
        if self.path == "/api/backups":
            return self.send(200, {"backups": backup_list()})
        if self.path == "/api/ping":
            global last_ping
            last_ping = time.time()
            return self.send(200, {"ok": True, "app": "libros-leidos", "version": VERSION})
        m = re.fullmatch(r"/cover/(\d+|u[0-9a-f]{12,40})-([SML])\.jpg", self.path)
        if m:
            path = cover_path(m.group(1), m.group(2))
            if not path:
                return self.send(404, {"error": "sin portada"})
            with open(path, "rb") as f:
                data = f.read()
            self.send_response(200)
            self.send_header("Content-Type", (image_type(data) or (".jpg", "image/jpeg"))[1])
            self.send_header("Cache-Control", "max-age=31536000")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
            return
        if self.path == "/api/ol/status":
            return self.send(200, dict(ol_job))
        if self.path.startswith("/hardcover/callback"):
            ok, msg = hc_callback(self.path.partition("?")[2], PORT)
            msg = html_escape(msg)
            page = (f"<!doctype html><meta charset='utf-8'><title>Libros Leídos · Hardcover</title>"
                    f"<body style='font:16px system-ui;background:#121211;color:#f0efec;display:grid;place-items:center;height:90vh'>"
                    f"<div style='max-width:460px;text-align:center'><div style='font-size:40px'>{'✅' if ok else '⚠️'}</div>"
                    f"<p>{msg}</p></div>")
            return self.send(200, page.encode("utf-8"), "text/html")
        if self.path == "/api/hardcover/status":
            t = hc_tokens()
            return self.send(200, {"configured": bool(hc_client_id()), "connected": bool(t.get("access_token")),
                                   "username": t.get("username", ""), "connected_at": t.get("connected_at", ""),
                                   "push": {k: v for k, v in hc_push_state.items()}})
        if self.path == "/api/data":
            data = {k: read_csv(k) for k in FILES}
            data["settings"] = load_settings()
            data["last_backup"] = last_backup()
            data["backup_folders"] = folder_status()
            data["cloud_suggestions"] = detect_cloud_roots()
            data["today"] = datetime.now().strftime("%Y-%m-%d")
            data["version"] = VERSION
            data["root"] = ROOT
            return self.send(200, data)
        self.send(404, {"error": "not found"})

    def do_POST(self):
        if not self.host_ok():
            return
        # Only the app's own page may change anything: another web page open in the browser cannot.
        origin = self.headers.get("Origin", "")
        if origin and origin not in (f"http://127.0.0.1:{PORT}", f"http://localhost:{PORT}"):
            return self.send(403, {"error": "forbidden"})
        if self.headers.get("Sec-Fetch-Site", "same-origin") not in ("same-origin", "none"):
            return self.send(403, {"error": "forbidden"})
        # JSON only: a plain HTML form on another site cannot send this type without the browser asking us first
        if (self.headers.get("Content-Type") or "").split(";")[0].strip().lower() != "application/json":
            return self.send(415, {"error": "Se esperaba JSON"})
        try:
            length = int(self.headers.get("Content-Length", 0))
            if length < 0 or length > MAX_BODY:
                return self.send(413, {"error": "Archivo demasiado grande (máximo 80 MB)."})
            body = json.loads(self.rfile.read(length) or b"{}")
            if not isinstance(body, dict):
                raise ValueError
        except (ValueError, json.JSONDecodeError):
            return self.send(400, {"error": "JSON incorrecto"})
        try:
            return self.route(body)
        except ImportError:
            return self.send(500, {"error": "Falta openpyxl: ejecuta  python -m pip install --user openpyxl"})
        except PermissionError:
            return self.send(500, {"error": "No se pudo escribir el archivo: ¿lo tienes abierto en Excel?"})

    def route(self, body):
        if self.path == "/api/save":
            key = body.get("file")
            if key not in FILES or not isinstance(body.get("rows"), list):
                return self.send(400, {"error": "archivo desconocido"})
            with save_lock:
                rows = clean(key, body["rows"])
                write_csv(key, rows)
            # send the rows back exactly as they read from the CSV (all text), so the page sees the same types as after a reload
            return self.send(200, {"ok": True, "rows": [{k: "" if v is None else str(v) for k, v in r.items()} for r in rows]})
        if self.path == "/api/import/preview":
            try:
                data = base64.b64decode(body.get("data") or "")
                return self.send(200, import_preview(body.get("name") or "", data))
            except ImportError:
                raise
            except Exception as e:
                return self.send(400, {"error": f"No se pudo leer el Excel: {e}"})
        if self.path == "/api/import/apply":
            today = datetime.now().strftime("%Y-%m-%d")
            books = read_csv("books") + [dict(b, id="") for b in body.get("books") or []]
            tr = read_csv("to_read") + [dict(t, id="", added=today) for t in body.get("to_read") or []]
            write_csv("books", clean("books", books))
            write_csv("to_read", clean("to_read", tr))
            return self.send(200, {"ok": True})
        if self.path == "/api/export":
            path = make_export(body.get("ids"), body.get("label"), body.get("format") or "xlsx",
                               body.get("what") or "books", body.get("sep") or ";", bool(body.get("approx_dates")))
            if not body.get("quiet"):
                show_in_explorer(path)
            return self.send(200, {"message": f"Guardado en exports\\{os.path.basename(path)}", "path": path})
        if self.path in ("/api/backups/preview", "/api/backups/restore"):
            try:
                if body.get("name") is not None:
                    books, to_read, full = read_backup(name=body.get("name"))
                else:
                    books, to_read, full = read_backup(data=base64.b64decode(body.get("data") or ""))
            except ValueError as e:
                return self.send(400, {"error": str(e)})
            if not books and not to_read:
                return self.send(400, {"error": "La copia está vacía: no tiene ninguna obra"})
            if self.path.endswith("/preview"):
                return self.send(200, backup_preview(books, to_read, full))
            with save_lock:
                safety, _, _ = make_backup()   # the current state is kept, so a restore can be undone
                write_csv("books", clean("books", books))
                write_csv("to_read", clean("to_read", to_read))
            return self.send(200, {"ok": True, "safety": os.path.basename(safety), "books": len(books),
                                   "last_backup": last_backup()})
        if self.path == "/api/backup":
            path, copied, failed = make_backup()
            if not body.get("quiet"):
                show_in_explorer(path)
            msg = "Backup guardado en la carpeta backups"
            if copied:
                msg += f" + {len(copied)} carpeta{'s' if len(copied) > 1 else ''} de copia"
            if failed:
                msg += f" · ⚠ no se pudo copiar a: {', '.join(failed)}"
            return self.send(200, {"message": msg, "last_backup": last_backup(), "backup_folders": folder_status()})
        if self.path == "/api/cover-upload":
            try:
                return self.send(200, {"cover": save_user_cover(base64.b64decode(body.get("data") or ""))})
            except ValueError as e:
                return self.send(400, {"error": str(e)})
        if self.path == "/api/lookup":
            try:
                return self.send(200, {"results": ol_lookup(cell_text(body.get("q"))[:200])})
            except OSError as e:
                return self.send(502, {"error": f"No se pudo buscar en Open Library (¿hay internet?): {e}"})
        if self.path == "/api/ol/enrich":
            if ol_job.get("running"):
                return self.send(409, {"error": "Ya se está completando la biblioteca."})
            ol_job.clear()
            ol_job.update(running=True, done=0, total=0, matched=0, not_found=[], errors=[], current="")
            threading.Thread(target=ol_enrich, daemon=True).start()
            return self.send(200, {"ok": True})
        if self.path == "/api/ol/cancel":
            ol_job["cancel"] = True
            return self.send(200, {"ok": True})
        if self.path == "/api/hardcover/login":
            if not hc_client_id():
                return self.send(400, {"error": "Esta versión de la app aún no tiene configurada la conexión con Hardcover."})
            return self.send(200, {"url": hc_login_url(PORT)})
        if self.path == "/api/hardcover/logout":
            t = hc_tokens()
            if t.get("access_token"):
                try:
                    hc_http(HC_REVOKE, {"token": t.get("refresh_token") or t["access_token"], "client_id": hc_client_id()}, form=True)
                except Exception:
                    pass
            try:
                os.remove(HC_FILE)
            except OSError:
                pass
            return self.send(200, {"ok": True})
        if self.path == "/api/hardcover/preview":
            try:
                return self.send(200, hc_preview())
            except HardcoverError as e:
                return self.send(400, {"error": str(e)})
            except OSError as e:
                return self.send(502, {"error": f"No se pudo conectar con Hardcover: {e}"})
        if self.path == "/api/hardcover/push":
            with hc_lock:
                if hc_push_state.get("running"):
                    return self.send(409, {"error": "Ya se están enviando libros."})
                if body.get("cancel"):
                    return self.send(200, {"ok": True})
                hc_push_state.clear()
                hc_push_state.update(running=True, done=0, total=0, already=0, added=[], not_found=[], errors=[], current="")
            threading.Thread(target=hc_push, args=(body.get("ids"), bool(body.get("to_read", True))), daemon=True).start()
            return self.send(200, {"ok": True})
        if self.path == "/api/hardcover/cancel":
            hc_push_state["cancel"] = True
            return self.send(200, {"ok": True})
        if self.path == "/api/pick-folder":
            try:
                return self.send(200, {"path": pick_folder()})
            except (OSError, subprocess.SubprocessError) as e:
                return self.send(500, {"error": f"No se pudo abrir el selector de carpetas: {e}"})
        if self.path == "/api/open":
            target = {"backups": XLSX_BACKUP_DIR, "exports": EXPORT_DIR, "data": DATA_DIR, "root": ROOT}.get(body.get("folder"))
            if not target:
                return self.send(400, {"error": "carpeta desconocida"})
            os.makedirs(target, exist_ok=True)
            try:
                open_path(target)
            except OSError as e:
                return self.send(500, {"error": f"No se pudo abrir la carpeta: {e}"})
            return self.send(200, {"ok": True})
        if self.path == "/api/settings":
            s = load_settings()
            if "backup_days" in body:
                try:
                    s["backup_days"] = max(0, float(body["backup_days"]))
                    if s["backup_days"].is_integer():
                        s["backup_days"] = int(s["backup_days"])
                except (TypeError, ValueError):
                    pass
            if body.get("lang") in UI_LANGS and body["lang"] != s.get("lang"):
                old = LEGENDS.get(s.get("lang"), LEGEND_ES)
                if all(s["legend"].get(k, "") == v for k, v in old.items()):  # legend never edited: follow the language
                    s["legend"] = dict(LEGENDS[body["lang"]])
                s["lang"] = body["lang"]
            if "max_stars" in body:
                new = to_int(body["max_stars"], 5, 10)
                old = s["max_stars"]
                if new and new != old:
                    books = read_csv("books")
                    if body.get("convert"):
                        # proportional: 7 of 7 -> 10 of 10, 4 of 7 -> 6 of 10 ...
                        conv = lambda r: max(1, min(new, round(r * new / old)))
                        for bk in books:
                            r = to_int(bk.get("rating"), 1, 10)
                            if r:
                                bk["rating"] = conv(min(r, old))
                        legend = {}
                        for k in range(old, 0, -1):
                            text = s["legend"].get(str(k), "")
                            if text and str(conv(k)) not in legend:
                                legend[str(conv(k))] = text
                        s["legend"] = {str(k): legend.get(str(k), "") for k in range(1, 11)}
                    s["max_stars"] = new
                    save_settings(s)
                    write_csv("books", clean("books", books))  # also caps ratings above the new maximum
            if isinstance(body.get("goals"), dict):
                # reading goal per year: {"2027": 20}; 0 or empty removes it
                goals = dict(s.get("goals") or {})
                for y, n in list(body["goals"].items())[:50]:
                    if not re.fullmatch(r"(19|20)\d\d", str(y)):
                        continue
                    n = to_int(n, 0, 9999)
                    if n:
                        goals[str(y)] = n
                    else:
                        goals.pop(str(y), None)
                s["goals"] = goals
            if isinstance(body.get("card_order"), dict):
                # order of the cards of Resumen / Estadísticas, chosen with "Personalizar"
                order = {}
                for tab in ("overview", "stats"):
                    ids = body["card_order"].get(tab)
                    if isinstance(ids, list):
                        order[tab] = [c for c in ids if isinstance(c, str) and re.fullmatch(r"[a-z0-9-]{1,40}", c)][:40]
                s["card_order"] = order
            if isinstance(body.get("card_wide"), list):
                s["card_wide"] = [c for c in body["card_wide"] if isinstance(c, str) and re.fullmatch(r"[a-z0-9-]{1,40}", c)][:40]
            if isinstance(body.get("hidden_cards"), list):
                s["hidden_cards"] = [c for c in body["hidden_cards"] if isinstance(c, str) and re.fullmatch(r"[a-z0-9-]{1,40}", c)][:60]
            if isinstance(body.get("filters"), list):
                allowed = ("q", "year", "decade", "from", "to", "author", "stars", "form", "genre", "lang", "type", "notes")
                s["filters"] = [f for f in allowed if f in body["filters"]]
            if isinstance(body.get("formats"), list):
                fmts, seen = [], set()
                for f in body["formats"]:
                    if not isinstance(f, dict):
                        continue
                    fid = re.sub(r"[^A-Z0-9_]", "", cell_text(f.get("id")).upper())[:30]
                    name = cell_text(f.get("name")).strip()[:40]
                    if not fid:
                        fid = new_format_id(name, fmts)
                    if fid in seen or (not name and fid not in FORMAT_DEFAULT_NAMES):
                        continue
                    seen.add(fid)
                    fmts.append({"id": fid, "name": name})
                used = {b["type"] for b in read_csv("books")}
                for f in s["formats"]:  # a format still used by some book is never dropped
                    if f["id"] not in seen and (f["id"] in used or f["id"] == "BOOK"):
                        fmts.append(f)
                s["formats"] = fmts
            if isinstance(body.get("backup_folders"), list):
                seen, folders = set(), []
                for p in body["backup_folders"]:
                    p = os.path.normpath(cell_text(p)) if cell_text(p) else ""
                    if p and os.path.isabs(p) and os.path.normcase(p) not in seen:
                        seen.add(os.path.normcase(p))
                        folders.append(p)
                s["backup_folders"] = folders
            if isinstance(body.get("legend"), dict):
                for k, v in body["legend"].items():
                    if k in s["legend"]:
                        s["legend"][k] = cell_text(v)
            save_settings(s)
            return self.send(200, s)
        self.send(404, {"error": "not found"})


def browser_candidates():
    """Chromium-type browsers that can open the app in its own window (--app=)."""
    if IS_WIN:
        pf = [os.environ.get(k, "") for k in ("ProgramFiles(x86)", "ProgramFiles", "LOCALAPPDATA")]
        rel = [r"Microsoft\Edge\Application\msedge.exe", r"Google\Chrome\Application\chrome.exe",
               r"BraveSoftware\Brave-Browser\Application\brave.exe"]
        return [os.path.join(b, r) for r in rel for b in pf if b]
    if IS_MAC:
        apps = ["Google Chrome", "Microsoft Edge", "Brave Browser", "Chromium", "Vivaldi"]
        return [f"/Applications/{a}.app/Contents/MacOS/{a}" for a in apps] + \
               [os.path.expanduser(f"~/Applications/{a}.app/Contents/MacOS/{a}") for a in apps]
    names = ["google-chrome", "google-chrome-stable", "chromium", "chromium-browser", "microsoft-edge",
             "microsoft-edge-stable", "brave-browser", "vivaldi"]
    return [w for w in (shutil.which(n) for n in names) if w]


IDLE_LIMIT = 300
last_ping = time.time()


def open_window(url):
    """Open the app in its own window (no tabs or address bar) if possible, else in the default browser."""
    for exe in browser_candidates():
        if os.path.exists(exe):
            try:
                subprocess.Popen([exe, f"--app={url}", "--window-size=1400,900"],
                                 stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                return
            except OSError:
                continue
    webbrowser.open(url)


def port_status(port):
    """'free', 'ours' (Libros Leídos already running there) or 'other'."""
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(1)
        if s.connect_ex(("127.0.0.1", port)) != 0:
            return "free"
    try:
        from urllib.request import urlopen
        with urlopen(f"http://127.0.0.1:{port}/api/ping", timeout=2) as r:
            return "ours" if json.load(r).get("app") == "libros-leidos" else "other"
    except Exception:
        return "other"


def main():
    global PORT
    for arg in sys.argv:
        if arg.startswith("--pick-folder="):
            return pick_folder_child(arg.split("=", 1)[1])
    for _ in range(10):  # another program on our port: try the next one
        st = port_status(PORT)
        if st != "other":
            break
        PORT += 1
    url = f"http://127.0.0.1:{PORT}"
    if st == "ours":  # already running: just show it
        if "--no-browser" not in sys.argv:
            open_window(url)
        return
    server = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    print(f"Libros Leídos {VERSION} en {url} · datos en {ROOT}")

    def backups():  # al arrancar y luego cada hora
        while True:
            backup_if_due()
            time.sleep(3600)
    threading.Thread(target=backups, daemon=True).start()
    threading.Thread(target=prefetch_covers, daemon=True).start()  # covers missing on this computer (e.g. after a restore)
    if "--app" in sys.argv or FROZEN:  # the installed app stops a few minutes after its window is closed
        def watch():
            while True:
                time.sleep(15)
                if time.time() - last_ping > IDLE_LIMIT:
                    server.shutdown()
                    return
        threading.Thread(target=watch, daemon=True).start()
    if "--no-browser" not in sys.argv:
        threading.Timer(0.5, lambda: open_window(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    try:
        main()
    except Exception:  # the installed app has no console: leave the error in a file
        import traceback
        with open(os.path.join(ROOT, "error.log"), "a", encoding="utf-8") as f:
            f.write(f"\n--- {datetime.now():%Y-%m-%d %H:%M:%S} · {VERSION} · {sys.platform}\n{traceback.format_exc()}")
        raise
