"""Builds the downloadable version of Libros Leídos for the computer it runs on.

    python -m pip install -r packaging/requirements.txt
    python packaging/build.py

Output in packaging/out/:
  Windows  LibrosLeidos-<ver>-Windows-Setup.exe   (if Inno Setup 6 is installed)  +  ...-Windows-portable.zip
  macOS    LibrosLeidos-<ver>-macOS.dmg
  Linux    LibrosLeidos-<ver>-Linux.tar.gz          (with install.sh)

PyInstaller cannot cross-compile: build each system on that system (or let GitHub Actions do it,
see .github/workflows/build.yml). The user's own data (data/, backups/…) is never included.
"""
import glob
import os
import re
import shutil
import subprocess
import sys
import tarfile
import zipfile

for _s in (sys.stdout, sys.stderr):  # Windows consoles (cp1252) can't print "»" / "✓"
    try:
        _s.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
APP = os.path.join(ROOT, "app")
BUILD, DIST, OUT = (os.path.join(HERE, d) for d in ("build", "dist", "out"))
NAME = "Libros Leidos"          # program / folder name (no accent: safer in paths)
SLUG = "LibrosLeidos"
IS_WIN, IS_MAC = sys.platform == "win32", sys.platform == "darwin"


def version():
    with open(os.path.join(APP, "server.py"), encoding="utf-8") as f:
        return re.search(r'^VERSION = "([^"]+)"', f.read(), re.M).group(1)


def run(cmd, **kw):
    print("»", " ".join(str(c) for c in cmd))
    subprocess.run(cmd, check=True, **kw)


def pyinstaller():
    run([sys.executable, os.path.join(APP, "make_icon.py")])
    sep = os.pathsep
    icon = os.path.join(APP, "icon.icns" if IS_MAC else "icon.ico")
    cmd = [sys.executable, "-m", "PyInstaller", os.path.join(APP, "server.py"),
           "--name", NAME, "--windowed", "--noconfirm", "--clean", "--onedir",
           "--icon", icon,
           "--add-data", f"{os.path.join(APP, 'index.html')}{sep}.",
           "--add-data", f"{os.path.join(APP, 'icon.ico')}{sep}.",
           "--add-data", f"{os.path.join(APP, 'icon.png')}{sep}.",
           "--add-data", f"{os.path.join(APP, 'assets')}{sep}assets",
           "--hidden-import", "openpyxl", "--hidden-import", "tkinter", "--hidden-import", "tkinter.filedialog",
           "--distpath", DIST, "--workpath", BUILD, "--specpath", BUILD]
    for js in sorted(glob.glob(os.path.join(APP, "i18n_*.js"))):  # interface languages
        cmd += ["--add-data", f"{js}{sep}."]
    if IS_MAC:
        cmd += ["--osx-bundle-identifier", "app.librosleidos"]
    run(cmd)


def build_windows(ver):
    folder = os.path.join(DIST, NAME)
    # portable zip: unzip anywhere; a "data" folder next to the .exe keeps the books there
    zpath = os.path.join(OUT, f"{SLUG}-{ver}-Windows-portable.zip")
    with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
        for base, _, files in os.walk(folder):
            for f in files:
                full = os.path.join(base, f)
                z.write(full, os.path.join(NAME, os.path.relpath(full, folder)))
        z.writestr(f"{NAME}/portable.txt", "Con este archivo, tus libros se guardan en esta misma carpeta.\r\n")
    print("✓", zpath)
    iscc = next((p for p in (shutil.which("ISCC"),
                             os.path.join(os.environ.get("ProgramFiles(x86)", ""), "Inno Setup 6", "ISCC.exe"),
                             os.path.join(os.environ.get("ProgramFiles", ""), "Inno Setup 6", "ISCC.exe"),
                             os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Inno Setup 6", "ISCC.exe"))
                 if p and os.path.exists(p)), None)
    if not iscc:
        print("! Inno Setup 6 no está instalado: solo se ha creado el zip portátil (https://jrsoftware.org/isinfo.php)")
        return
    run([iscc, f"/DAppVersion={ver}", f"/DSourceDir={folder}", f"/DOutDir={OUT}", f"/DIconFile={os.path.join(APP, 'icon.ico')}",
         os.path.join(HERE, "windows", "installer.iss")])


def build_mac(ver):
    app = os.path.join(DIST, f"{NAME}.app")
    stage = os.path.join(BUILD, "dmg")
    shutil.rmtree(stage, ignore_errors=True)
    os.makedirs(stage)
    shutil.copytree(app, os.path.join(stage, f"{NAME}.app"), symlinks=True)
    os.symlink("/Applications", os.path.join(stage, "Aplicaciones"))
    dmg = os.path.join(OUT, f"{SLUG}-{ver}-macOS.dmg")
    if os.path.exists(dmg):
        os.remove(dmg)
    run(["hdiutil", "create", "-volname", "Libros Leídos", "-srcfolder", stage, "-ov", "-format", "UDZO", dmg])
    print("✓", dmg)


def build_linux(ver):
    folder = os.path.join(DIST, NAME)
    for f in ("install.sh", "libros-leidos.desktop"):
        shutil.copy2(os.path.join(HERE, "linux", f), os.path.join(folder, f))
    os.chmod(os.path.join(folder, "install.sh"), 0o755)
    shutil.copy2(os.path.join(APP, "icon.png"), os.path.join(folder, "icon.png"))
    tpath = os.path.join(OUT, f"{SLUG}-{ver}-Linux.tar.gz")
    with tarfile.open(tpath, "w:gz") as t:
        t.add(folder, arcname="libros-leidos")
    print("✓", tpath)


def main():
    ver = version()
    for d in (BUILD, DIST):
        shutil.rmtree(d, ignore_errors=True)
    os.makedirs(OUT, exist_ok=True)
    pyinstaller()
    (build_windows if IS_WIN else build_mac if IS_MAC else build_linux)(ver)


if __name__ == "__main__":
    main()
