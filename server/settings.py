"""DocHub Settings.xlsx — the editable "map" DocHub reads its names from.

The workbook sits in the shared folder (next to "Open DocHub.bat"). Edit it in
Excel and DocHub picks up the change on the next page refresh. It holds only
names and settings, never documents:

  Settings         documents folder location, dashboard title
  Statuses         sign-off stages: order, colour, whether it counts as signed off
  Models           folder name -> display name, order, show / hide
  Milestones       folder name -> display name, order, target date, show / hide
  Variants         folder name -> display name, show / hide
  Document types   type name + text its file names contain (for the dashboard)

Anything missing falls back to sensible defaults, and folders that are not listed
still appear under their folder name (the Settings page lists them).
"""
from __future__ import annotations

import datetime as dt
import os
import threading
from pathlib import Path

SETTINGS_NAME = "DocHub Settings.xlsx"

# Ordinal blue ramp: darker = further along (validated: monotone lightness, 2:1 light end).
DEFAULT_STATUSES = [
    {"name": "Draft", "order": 1, "color": "#84b9f3", "signedOff": False,
     "description": "Being prepared, not yet submitted"},
    {"name": "In Review", "order": 2, "color": "#338ced", "signedOff": False,
     "description": "Submitted, waiting for sign-off"},
    {"name": "Approved", "order": 3, "color": "#1b64be", "signedOff": True,
     "description": "Signed off by the reviewers"},
    {"name": "Released", "order": 4, "color": "#0e3d7e", "signedOff": True,
     "description": "Signed off and released"},
]
DEFAULTS = {"documentsFolder": ".", "title": "Engineering Document Dashboard", "organisation": "",
            "register": "DocHub.xlsx"}

_lock = threading.Lock()
_cache: dict = {}


def _text(v) -> str:
    return "" if v is None else str(v).strip()


def _yes(v, default=True) -> bool:
    t = _text(v).lower()
    if not t:
        return default
    return t in ("yes", "y", "true", "1", "x", "✓")


def _num(v, default):
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def _color(v, default):
    t = _text(v)
    if len(t) == 7 and t.startswith("#"):
        return t
    if len(t) == 6 and all(ch in "0123456789abcdefABCDEF" for ch in t):
        return "#" + t
    return default


def _date(v):
    if isinstance(v, dt.datetime):
        return v.date().isoformat()
    if isinstance(v, dt.date):
        return v.isoformat()
    t = _text(v)
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d-%b-%Y", "%d %b %Y"):
        try:
            return dt.datetime.strptime(t, fmt).date().isoformat()
        except ValueError:
            pass
    return None


def _rows(ws):
    """Data rows as dicts keyed by the header row (case-insensitive)."""
    it = ws.iter_rows(values_only=True)
    header = None
    for row in it:  # the header is the first row with 2+ filled cells (row 1 may be a note)
        if row and sum(1 for c in row if _text(c)) >= 2:
            header = [_text(c).lower() for c in row]
            break
    if not header:
        return []
    out = []
    for row in it:
        if not row or all(c is None or _text(c) == "" for c in row):
            continue
        out.append({header[i]: row[i] for i in range(min(len(header), len(row))) if header[i]})
    return out


def _pick(row, *names):
    for n in names:
        if n in row and _text(row[n]) != "":
            return row[n]
    return None


def default_settings() -> dict:
    return {**DEFAULTS, "statuses": [dict(s) for s in DEFAULT_STATUSES], "models": {}, "milestones": {},
            "variants": {}, "types": [], "file": None, "loaded": None, "errors": []}


def parse(path: Path) -> dict:
    from openpyxl import load_workbook

    s = default_settings()
    s["file"] = str(path)
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        names = {n.lower(): n for n in wb.sheetnames}

        if "settings" in names:
            for row in _rows(wb[names["settings"]]):
                key = _text(_pick(row, "setting", "name")).lower()
                val = _pick(row, "value")
                if key.startswith("documents folder"):
                    s["documentsFolder"] = _text(val) or "."
                elif key.startswith("register"):
                    s["register"] = _text(val) or DEFAULTS["register"]
                elif key.startswith("dashboard title"):
                    s["title"] = _text(val) or DEFAULTS["title"]
                elif key.startswith("organisation") or key.startswith("organization"):
                    s["organisation"] = _text(val)

        if "statuses" in names:
            statuses = []
            for i, row in enumerate(_rows(wb[names["statuses"]])):
                name = _text(_pick(row, "status", "name"))
                if not name:
                    continue
                d = DEFAULT_STATUSES[i] if i < len(DEFAULT_STATUSES) else DEFAULT_STATUSES[-1]
                statuses.append({
                    "name": name,
                    "order": _num(_pick(row, "order"), i + 1),
                    "color": _color(_pick(row, "colour", "color"), d["color"]),
                    "signedOff": _yes(_pick(row, "signed off?", "signed off", "counts as signed off"), False),
                    "description": _text(_pick(row, "description", "meaning")),
                })
            if statuses:
                s["statuses"] = sorted(statuses, key=lambda x: x["order"])

        for sheet, key in (("models", "models"), ("milestones", "milestones"), ("variants", "variants")):
            if sheet not in names:
                continue
            for i, row in enumerate(_rows(wb[names[sheet]])):
                folder = _text(_pick(row, "folder name", "folder"))
                if not folder:
                    continue
                entry = {
                    "folder": folder,
                    "label": _text(_pick(row, "display name", "name")) or folder,
                    "order": _num(_pick(row, "order"), i + 1),
                    "show": _yes(_pick(row, "show", "show (yes/no)"), True),
                    "description": _text(_pick(row, "description")),
                }
                if key == "milestones":
                    entry["target"] = _date(_pick(row, "target date", "target"))
                if key == "variants":
                    entry["model"] = _text(_pick(row, "model folder", "model"))
                s[key][folder.lower()] = entry

        if "document types" in names:
            for i, row in enumerate(_rows(wb[names["document types"]])):
                name = _text(_pick(row, "type", "document type", "name"))
                contains = _text(_pick(row, "file name contains", "contains", "match"))
                if name and contains:
                    s["types"].append({"name": name, "contains": [c.strip().lower() for c in contains.split(";")
                                                                  if c.strip()],
                                       "order": _num(_pick(row, "order"), i + 1)})
            s["types"].sort(key=lambda t: t["order"])
    finally:
        wb.close()
    return s


def load(root: Path) -> dict:
    """Settings from <root>/DocHub Settings.xlsx (cached until the file changes)."""
    path = Path(root) / SETTINGS_NAME
    try:
        st = path.stat()
    except OSError:
        return default_settings()
    key = (str(path), st.st_mtime_ns, st.st_size)
    with _lock:
        if key in _cache:
            return _cache[key]
    try:
        s = parse(path)
        s["loaded"] = dt.datetime.fromtimestamp(st.st_mtime).astimezone().isoformat(timespec="seconds")
    except Exception as exc:  # noqa: BLE001 - a half-saved or locked file must not stop DocHub
        s = default_settings()
        s["file"] = str(path)
        s["errors"].append(f"Could not read {SETTINGS_NAME}: {exc}")
    with _lock:
        _cache.clear()
        _cache[key] = s
    return s


def documents_folder(root: Path) -> Path:
    """The documents folder named in the settings (relative to the settings file), else root."""
    value = load(root).get("documentsFolder") or "."
    value = os.path.expandvars(os.path.expanduser(value.strip().strip('"')))
    p = Path(value)
    if not p.is_absolute():
        p = Path(root) / p
    return Path(os.path.abspath(p))


def label(settings: dict, level: str, folder: str) -> dict:
    """{'label', 'order', 'show', ...} for a folder at level models/milestones/variants."""
    entry = settings.get(level, {}).get((folder or "").lower())
    if entry:
        return entry
    return {"folder": folder, "label": folder, "order": 10_000, "show": True, "mapped": False}


def doc_type(settings: dict, file_name: str) -> str:
    low = (file_name or "").lower()
    for t in settings.get("types", []):
        if any(c in low for c in t["contains"]):
            return t["name"]
    return "Other"
