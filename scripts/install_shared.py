"""Install (or update) DocHub inside a team's shared OneDrive / SharePoint folder.

    python scripts/install_shared.py "C:\\Users\\me\\OneDrive - Company\\Dashboard"

Afterwards the shared folder contains:

    Open DocHub.bat          <- everyone double-clicks this
    .dochub/app/             <- the app (server, web page, bundled packages)

Each person runs their own copy on their own PC (it listens on that PC only)
against the same OneDrive-synced documents. Run this again to update everyone.
"""
import datetime as dt
import shutil
import subprocess
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent

LAUNCHER = r"""@echo off
rem  DocHub launcher - keep this file in the shared Dashboard folder.
rem  Double-click it: DocHub starts on THIS PC (nothing is shared on the network)
rem  and opens in your browser. Close the minimised "DocHub" window to stop it.
setlocal
set PYTHONDONTWRITEBYTECODE=1
set "ROOT=%~dp0."
set "APP=%~dp0.dochub\app\run.py"
if not exist "%APP%" goto no_app

py -3 -c "pass" >nul 2>nul
if not errorlevel 1 goto run_py
python -c "pass" >nul 2>nul
if not errorlevel 1 goto run_python
goto no_python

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

    if vendor_backup:
        vendor_backup.rename(app / "vendor")
        print("Kept the bundled packages (use --refresh-packages to reinstall them).")
    elif "--no-packages" not in argv:
        print("Bundling the Python packages DocHub needs (flask, openpyxl, waitress)…")
        res = subprocess.run([sys.executable, "-m", "pip", "install", "--quiet", "--no-compile", "--upgrade",
                              "--target", str(app / "vendor"), "-r", str(app / "requirements.txt")])
        if res.returncode != 0:
            print("Could not bundle the packages. Each person will need:  python -m pip install flask openpyxl waitress")

    (dest / "Open DocHub.bat").write_text(LAUNCHER.replace("\n", "\r\n"), encoding="ascii")
    print(f"\nDone. In {dest}:\n  • Open DocHub.bat   ← share this with your team (it is already in the shared folder)\n"
          f"  • .dochub\\app       ← the app; run this installer again to update everyone\n")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
