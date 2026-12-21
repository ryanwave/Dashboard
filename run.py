"""Start DocHub on this PC.

    python run.py --open                  # serve the default folder and open the browser
    python run.py --root "D:\\OneDrive - Company\\Dashboard" --open
    python run.py --check                 # test that every document opens, then exit

DocHub listens on this PC only (127.0.0.1). For a team, install it inside the
shared OneDrive folder (see "Install to OneDrive folder.bat"): everyone then
double-clicks "Open DocHub.bat" there and runs their own copy against the same,
OneDrive-synced documents — no server, nobody's laptop has to stay on.
"""
import argparse
import os
import socket
import sys
import threading
import webbrowser
from pathlib import Path

# Keep the shared OneDrive folder clean: no __pycache__ folders synced to everyone.
sys.dont_write_bytecode = True
# Never let openpyxl load lxml: on locked-down PCs its DLL is blocked by IT policy.
os.environ.setdefault("OPENPYXL_LXML", "False")
# Packages bundled next to the app (installed into the shared folder) need no pip on each PC.
_VENDOR = Path(__file__).resolve().parent / "vendor"
if _VENDOR.is_dir():
    sys.path.insert(0, str(_VENDOR))

try:
    from server.app import create_app, default_root
except ImportError as exc:  # a required package is missing or blocked
    print(f"\n  DocHub could not start: {exc}\n")
    if "DLL" in str(exc) or "policy" in str(exc).lower():
        print("  A compiled add-on was blocked by your PC's Application Control policy.")
        print("  DocHub does not need it. Remove it with:   python -m pip uninstall -y lxml pillow\n")
    else:
        print("  Install the required packages with:   python -m pip install -r requirements.txt\n")
    sys.exit(1)

DEFAULT_PORT = 8765


def _running_dochub(port: int):
    """Root folder of a DocHub already listening on this port, else None."""
    import json
    import urllib.request
    # Never through the PC's web proxy (corporate PCs have one): this is a local check.
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    try:
        with opener.open(f"http://127.0.0.1:{port}/api/ping", timeout=1.5) as r:
            data = json.load(r)
        return data.get("root") if data.get("app") == "DocHub" else None
    except Exception:
        return None


def _port_free(host: str, port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        try:
            s.bind((host, port))
            return True
        except OSError:
            return False


def main():
    ap = argparse.ArgumentParser(description="DocHub - engineering document workspace")
    ap.add_argument("--root", default=default_root(), help="Folder containing Model/Milestone/Variant folders")
    ap.add_argument("--host", default="127.0.0.1",
                    help="127.0.0.1 = this PC only (default). 0.0.0.0 would expose it to the network.")
    ap.add_argument("--port", type=int, default=DEFAULT_PORT)
    ap.add_argument("--open", action="store_true", help="Open DocHub in the browser")
    ap.add_argument("--dev", action="store_true", help="Use the Flask development server")
    ap.add_argument("--check", action="store_true", help="Test that every document can be opened, then exit")
    args = ap.parse_args()

    if args.check:
        raise SystemExit(check(args.root))

    root = str(Path(os.path.abspath(args.root)))
    port = args.port
    for candidate in range(args.port, args.port + 20):
        running = _running_dochub(candidate)
        if running and os.path.normcase(running) == os.path.normcase(root):
            print(f"\n  DocHub is already running for this folder — opening http://localhost:{candidate}\n")
            if args.open:
                webbrowser.open(f"http://localhost:{candidate}/")
            return
        if not running and _port_free(args.host, candidate):
            port = candidate
            break
    else:
        print("  No free port found between", args.port, "and", args.port + 19)
        sys.exit(1)

    app = create_app(root)
    url = f"http://localhost:{port}/"
    print(f"\n  DocHub — documents in: {app.store.root}")
    print(f"  Open {url} in your browser. Keep this window open while you use DocHub (close it to stop).\n")
    if args.open:
        threading.Timer(1.2, lambda: webbrowser.open(url)).start()
    if args.dev:
        app.run(host=args.host, port=port, debug=True)
        return
    try:
        from waitress import serve
    except ImportError:
        app.run(host=args.host, port=port, threaded=True)
    else:
        serve(app, host=args.host, port=port, threads=8)


def check(root: str) -> int:
    """Try to open every document and print a report (useful for support)."""
    import time
    import warnings
    from server import excel_reader
    from server.storage import DocError, Store, check_readable

    warnings.filterwarnings("ignore")
    store = Store(root)
    docs = store.all_docs(supported_only=False)
    print(f"\nChecking {len(docs)} document(s) under {store.root}\n")
    bad = 0
    for f in docs:
        rel = store.rel(f)
        t = time.time()
        try:
            check_readable(f)
            model = excel_reader.read_workbook(str(f))
            cells = sum(s["maxRow"] * s["maxCol"] for s in model["sheets"])
            print(f"  OK    {time.time() - t:5.1f}s  {len(model['sheets'])} sheet(s), {cells:,} cells  {rel}")
        except DocError as e:
            bad += 1
            print(f"  FAIL  {rel}\n        {e.message}\n        {e.hint}")
        except Exception as e:  # noqa: BLE001 - report everything
            bad += 1
            print(f"  FAIL  {rel}\n        {type(e).__name__}: {e}")
    print(f"\n{len(docs) - bad} OK, {bad} failed\n")
    return 1 if bad else 0


if __name__ == "__main__":
    main()
