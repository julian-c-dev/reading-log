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

VERSION = "1.0.0"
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
    "books": ("data/books.csv", ["id", "title", "author", "language", "rating", "type", "form", "genre", "year", "notes"]),
    # owned = "" (no lo tengo) | "fisico" | "digital" | "ambos" | "si" (lo tengo, formato sin especificar)
    "to_read": ("data/to_read.csv", ["id", "title", "author", "owned", "notes", "added"]),
}
OWNED_LABEL = {"fisico": "Físico", "digital": "Digital", "ambos": "Físico y digital", "si": "Sí"}


def parse_owned(v):
    p = _plain(v)
    if not p or p in ("no", "false", "0"):
        return ""
    if "ambos" in p or "both" in p or ("fisic" in p and "digit" in p):
        return "ambos"
    if any(k in p for k in ("fisic", "papel", "physical", "paper", "libro")):
        return "fisico"
    if any(k in p for k in ("digit", "ebook", "kindle", "epub", "pdf")):
        return "digital"
    return "si"

DEFAULT_SETTINGS = {
    "max_stars": 7,   # escala de puntuación: de 5 a 10 estrellas
    "hidden_cards": [],  # tarjetas de Resumen / Estadísticas que el usuario ha ocultado
    "backup_days": 7,  # cada cuántos días se guarda un backup en Excel (0 = nunca automático)
    # filtros visibles en la barra de la Biblioteca / Estadísticas (orden fijo en la página)
    "filters": ["q", "year", "author", "stars", "form", "genre", "lang", "type"],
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
        return list(csv.DictReader(f))


def clean(key, rows):
    cols = FILES[key][1]
    out = []
    used = set()
    next_id = max([to_int(r.get("id")) or 0 for r in rows] + [0]) + 1
    top = load_settings()["max_stars"]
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
            r["type"] = (r["type"] or "BOOK").upper()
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
            r["year"] = to_int(r["year"], 1900, 2200)
        else:
            r["owned"] = parse_owned(r["owned"])
        out.append(r)
    if key == "books":
        out.sort(key=lambda r: (r["year"] == "", r["year"] or 0, r["author"].lower(), r["title"].lower()))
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
    if os.path.exists(SETTINGS):
        with open(SETTINGS, encoding="utf-8") as f:
            saved = json.load(f)
        s.update({k: v for k, v in saved.items() if k != "legend"})
        s["legend"].update(saved.get("legend") or {})
    return s


def save_settings(s):
    with open(SETTINGS, "w", encoding="utf-8") as f:
        json.dump(s, f, indent=2, ensure_ascii=False)


# ---------- Excel import ----------
HEADER_ALIASES = {
    "title": ["titulo", "title", "libro", "obra"],
    "author": ["autor", "author", "autora", "escritor"],
    "language": ["idioma", "language", "lengua", "lang"],
    "rating": ["puntuacion", "estrellas", "rating", "stars", "nota", "valoracion"],
    "type": ["tipo", "type"],
    "form": ["forma", "formato", "form", "categoria"],
    "genre": ["genero", "genre", "generos", "tema"],
    "year": ["ano", "year", "anoleido", "leido", "anodelectura", "fecha"],
    "notes": ["notas", "notes", "comentarios", "comentario"],
    "flag": ["lotengo", "tengo", "loten", "owned", "marcado", "flag", "formato"],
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


def parse_sheets(sheets):
    books, to_read, skipped_sheets = [], [], []
    for title, rows in sheets:
        rows = [r for r in rows if any(cell_text(v) for v in r)]
        if not rows:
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
                    to_read.append({"title": t, "author": vals[c["author"]] if "author" in c else "",
                                    "flag": vals[c["flag"]] if "flag" in c else "",
                                    "notes": vals[c["notes"]] if "notes" in c else ""})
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
    books, to_read, skipped = parse_sheets(read_upload(name, data))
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
    return {"books": new_b, "books_dup": dup_b, "to_read": new_t, "to_read_dup": dup_t, "skipped_sheets": skipped}


# ---------- Excel export / backups ----------
EXPORT_COLS = [("author", "Autor", 28), ("title", "Título", 44), ("language", "Idioma", 8), ("stars", "Estrellas", 11),
               ("rating", "Puntuación", 11), ("type", "Tipo", 9), ("form", "Forma", 16), ("genre", "Género", 30),
               ("year", "Año", 8), ("notes", "Notas", 40)]


TO_READ_HEADERS = ["Título", "Autor", "Lo tengo", "Notas", "Añadido"]


def book_out(b, for_excel=True):
    r = to_int(b.get("rating"), 1, 10)
    out = []
    for key, _, _ in EXPORT_COLS:
        if key == "stars":
            out.append("*" * r if r else "")
        elif key in ("rating", "year"):
            v = to_int(b.get(key)) if cell_text(b.get(key)) else None
            out.append(v if for_excel else ("" if v is None else v))
        else:
            out.append(cell_text(b.get(key)))
    return out


def to_read_out(t):
    return [t["title"], t["author"], OWNED_LABEL.get(t.get("owned") or parse_owned(t.get("flag")), ""), t["notes"], t["added"]]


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
        ws.append([h for _, h, _ in EXPORT_COLS])
        for c in ws[1]:
            c.font, c.fill = bold, fill
        for b in rows:
            ws.append(book_out(b))
        for i, (_, _, w) in enumerate(EXPORT_COLS):
            ws.column_dimensions[chr(65 + i)].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    if not only_to_read:
        book_sheet(title or "Libros", books)
        if books is all_books:
            book_sheet("Top", [b for b in all_books if to_int(b.get("rating")) == settings["max_stars"]])
    ws = wb.create_sheet("Por leer")
    ws.append(TO_READ_HEADERS)
    for c in ws[1]:
        c.font, c.fill = bold, fill
    for t in read_csv("to_read"):
        ws.append(to_read_out(t))
    for col, w in zip("ABCDE", (44, 28, 16, 40, 12)):
        ws.column_dimensions[col].width = w
    if not only_to_read:
        ws = wb.create_sheet("Leyenda")
        for n in range(settings["max_stars"], 0, -1):
            ws.append(["*" * n, n, settings["legend"].get(str(n), "")])
        ws.column_dimensions["A"].width = 10
        ws.column_dimensions["C"].width = 44
    return wb


def make_export(ids=None, label=None, fmt="xlsx", what="books", sep=";"):
    """fmt: xlsx | csv. what: books | to_read. ids: only these books (filtered list)."""
    books = None
    if what == "books" and ids is not None:
        idset = {str(i) for i in ids}
        books = [b for b in read_csv("books") if b["id"] in idset]
    os.makedirs(EXPORT_DIR, exist_ok=True)
    name = "Libros Leidos" if what == "books" else "Libros Leidos - Por leer"
    safe = re.sub(r"[^\w ,.-]+", "", label or "")[:60].strip() if what == "books" else ""
    suffix = f" - {safe}" if safe else ""
    path = os.path.join(EXPORT_DIR, f"{name} {datetime.now():%Y-%m-%d %H%M}{suffix}.{'csv' if fmt == 'csv' else 'xlsx'}")
    if fmt == "csv":
        sep = sep if sep in (";", ",", "\t") else ";"
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=sep)
            if what == "to_read":
                w.writerow(TO_READ_HEADERS)
                w.writerows(to_read_out(t) for t in read_csv("to_read"))
            else:
                w.writerow([h for _, h, _ in EXPORT_COLS])
                w.writerows(book_out(b, False) for b in (read_csv("books") if books is None else books))
    else:
        wb = make_workbook(books, "Libros (filtro)" if books is not None else None, only_to_read=what == "to_read")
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


def make_backup():
    """Excel backup in backups/ + a copy in every backup folder. Returns (path, copied_to, failed)."""
    os.makedirs(XLSX_BACKUP_DIR, exist_ok=True)
    path = os.path.join(XLSX_BACKUP_DIR, f"libros-backup-{datetime.now():%Y-%m-%d_%H%M%S}.xlsx")
    make_workbook().save(path)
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
class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass

    def send(self, code, body, ctype="application/json"):
        data = body if isinstance(body, bytes) else json.dumps(body, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype + "; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        if self.path in ("/", "/index.html"):
            with open(os.path.join(APP_DIR, "index.html"), "rb") as f:
                return self.send(200, f.read(), "text/html")
        if self.path == "/icon.ico":
            with open(os.path.join(APP_DIR, "icon.ico"), "rb") as f:
                return self.send(200, f.read(), "image/x-icon")
        if self.path == "/api/ping":
            global last_ping
            last_ping = time.time()
            return self.send(200, {"ok": True, "app": "libros-leidos", "version": VERSION})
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
        origin = self.headers.get("Origin", "")
        if origin and origin not in (f"http://127.0.0.1:{PORT}", f"http://localhost:{PORT}"):
            return self.send(403, {"error": "forbidden"})
        try:
            length = int(self.headers.get("Content-Length", 0))
            body = json.loads(self.rfile.read(length) or b"{}")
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
            rows = clean(key, body["rows"])
            write_csv(key, rows)
            return self.send(200, {"ok": True, "rows": rows})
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
                               body.get("what") or "books", body.get("sep") or ";")
            if not body.get("quiet"):
                show_in_explorer(path)
            return self.send(200, {"message": f"Guardado en exports\\{os.path.basename(path)}", "path": path})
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
            if isinstance(body.get("hidden_cards"), list):
                s["hidden_cards"] = [c for c in body["hidden_cards"] if isinstance(c, str) and re.fullmatch(r"[a-z0-9-]{1,40}", c)][:60]
            if isinstance(body.get("filters"), list):
                allowed = ("q", "year", "decade", "from", "to", "author", "stars", "form", "genre", "lang", "type", "notes")
                s["filters"] = [f for f in allowed if f in body["filters"]]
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
