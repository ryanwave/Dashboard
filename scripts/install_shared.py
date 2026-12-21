"""Install (or update) DocHub inside a team's shared OneDrive / SharePoint folder.

    python scripts/install_shared.py "C:\\Users\\me\\OneDrive - Company\\Dashboard"

Afterwards the shared folder contains:

    Open DocHub.bat          <- everyone double-clicks this (nothing to install)
    .dochub/python/          <- portable Python (official python.org build, signed)
    .dochub/app/             <- the app (server, web page, bundled packages)

Each person runs their own copy on their own PC (it listens on that PC only)
against the same OneDrive-synced documents. Run this again to update everyone.

Options:  --no-portable-python   don't add the portable Python (each PC needs its own)
          --refresh-packages     re-download the bundled packages
"""
import datetime as dt
import io
import shutil
import subprocess
import sys
import urllib.request
import zipfile
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent

# Official "embeddable" Windows build from python.org: no installer, no admin rights,
# executables digitally signed by the Python Software Foundation.
PY_VERSION = "3.13.17"
PY_URL = f"https://www.python.org/ftp/python/{PY_VERSION}/python-{PY_VERSION}-embed-amd64.zip"
PY_TAG = "".join(PY_VERSION.split(".")[:2])          # "313"

LAUNCHER = r"""@echo off
rem  DocHub launcher - keep this file in the shared Dashboard folder.
rem  Double-click it: DocHub starts on THIS PC (nothing is shared on the network)
rem  and opens in your browser. Close the minimised "DocHub" window to stop it.
setlocal
set PYTHONDONTWRITEBYTECODE=1
set "ROOT=%~dp0."
set "APP=%~dp0.dochub\app\run.py"
if not exist "%APP%" goto no_app

if exist "%~dp0.dochub\python\python.exe" goto run_portable
py -3 -c "pass" >nul 2>nul
if not errorlevel 1 goto run_py
python -c "pass" >nul 2>nul
if not errorlevel 1 goto run_python
goto no_python

:run_portable
start "DocHub" /min "%~dp0.dochub\python\python.exe" "%APP%" --root "%ROOT%" --open
exit /b 0

:run_py
start "DocHub" /min py -3 "%APP%" --root "%ROOT%" --open
exit /b 0

:run_python
start "DocHub" /min python "%APP%" --root "%ROOT%" --open
exit /b 0

:no_app
echo.
echo  The DocHub app files are missing from "%~dp0.dochub\app".
echo  Wait for OneDrive to finish syncing, or ask the DocHub owner to reinstall them.
echo.
pause
exit /b 1

:no_python
echo.
echo  DocHub needs Python 3, which was not found on this PC.
echo  Install it from your Company Portal / Software Center, or from
echo  https://www.python.org/downloads/  (per-user install - no admin rights needed;
echo  tick "Add python.exe to PATH"). Then double-click "Open DocHub.bat" again.
echo.
pause
exit /b 1
"""


def install_portable_python(dochub: Path) -> bool:
    """Download and unpack the embeddable Python into <shared>/.dochub/python."""
    target = dochub / "python"
    marker = target / "DOCHUB_PYTHON_VERSION.txt"
    if marker.is_file() and marker.read_text().strip() == PY_VERSION and (target / "python.exe").is_file():
        print(f"Portable Python {PY_VERSION} is already in place.")
    else:
        print(f"Downloading portable Python {PY_VERSION} from python.org (about 11 MB)…")
        try:
            with urllib.request.urlopen(PY_URL, timeout=120) as r:
                data = r.read()
            z = zipfile.ZipFile(io.BytesIO(data))
        except Exception as exc:  # noqa: BLE001
            print(f"  Could not download it ({exc}).\n  Download {PY_URL} yourself and unzip it into {target},"
                  " then run this installer again.")
            return False
        if target.exists():
            shutil.rmtree(target)
        target.mkdir(parents=True)
        z.extractall(target)
        marker.write_text(PY_VERSION + "\n")
    # Tell the portable Python where DocHub and its packages live (relative to python.exe).
    (target / f"python{PY_TAG}._pth").write_text(
        f"python{PY_TAG}.zip\n.\n../app\n../app/vendor\n", encoding="ascii")
    return True


def bundle_packages(app: Path, for_portable: bool) -> bool:
    cmd = [sys.executable, "-m", "pip", "install", "--quiet", "--no-compile", "--upgrade",
           "--target", str(app / "vendor"), "-r", str(app / "requirements.txt")]
    if for_portable:  # Windows packages for the portable Python, whatever PC runs this installer
        cmd += ["--platform", "win_amd64", "--python-version", PY_VERSION.rsplit(".", 1)[0],
                "--implementation", "cp", "--only-binary=:all:"]
    print("Bundling the Python packages DocHub needs (flask, openpyxl, waitress)…")
    ok = subprocess.run(cmd).returncode == 0
    # Drop optional compiled speed-ups (e.g. MarkupSafe's _speedups): they are unsigned, so an
    # Application Control policy would block them (with a pop-up). Pure-Python fallbacks are used.
    for f in list((app / "vendor").rglob("*.pyd")) + list((app / "vendor").rglob("*.so")):
        f.unlink()
    return ok


def main(argv):
    args = [a for a in argv if not a.startswith("--")]
    if not args:
        print(__doc__)
        return 2
    dest = Path(args[0].strip().strip('"')).expanduser()
    if not dest.is_dir():
        print(f"Folder not found: {dest}")
        return 1
    app = dest / ".dochub" / "app"
    vendor_backup = None
    if app.exists():
        if (app / "vendor").is_dir() and "--refresh-packages" not in argv:
            vendor_backup = dest / ".dochub" / f".vendor-keep-{dt.datetime.now():%Y%m%d%H%M%S}"
            (app / "vendor").rename(vendor_backup)
        shutil.rmtree(app)
    app.mkdir(parents=True)
    ignore = shutil.ignore_patterns("__pycache__", "*.pyc")
    shutil.copytree(REPO / "server", app / "server", ignore=ignore)
    shutil.copytree(REPO / "static", app / "static", ignore=ignore)
    for name in ("run.py", "requirements.txt"):
        shutil.copy2(REPO / name, app / name)
    (app / "VERSION.txt").write_text(f"Installed {dt.datetime.now():%Y-%m-%d %H:%M}\n", encoding="utf-8")

    portable = "--no-portable-python" not in argv and install_portable_python(dest / ".dochub")
    if vendor_backup:
        vendor_backup.rename(app / "vendor")
        print("Kept the bundled packages (use --refresh-packages to reinstall them).")
    elif "--no-packages" not in argv:
        if not bundle_packages(app, portable):
            print("Could not bundle the packages. Each person will need:  python -m pip install flask openpyxl waitress")

    (dest / "Open DocHub.bat").write_text(LAUNCHER.replace("\n", "\r\n"), encoding="ascii")
    sys.path.insert(0, str(REPO))
    from server.settings import SETTINGS_NAME
    from server.settings_template import create_settings
    had_settings = (dest / SETTINGS_NAME).exists()
    create_settings(dest)  # only if missing: never overwrites your edits
    print(("Kept your " if had_settings else "Created ") + f"{SETTINGS_NAME} (names, order, colours, folder location).")
    print(f"\nDone. In {dest}:\n  • Open DocHub.bat   ← everyone double-clicks this (already in the shared folder)\n"
          f"  • .dochub\\app       ← the app; run this installer again to update everyone\n"
          + (f"  • .dochub\\python    ← portable Python {PY_VERSION}: nothing to install on anyone's PC\n"
             if portable else ""))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
