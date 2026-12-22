"""Read the DocHub.xlsx register: the Excel workbook people fill in by hand.

When the register is found, it is the single source for the web dashboard:
documents, Model / Milestone / Variant, sign-off stage, owner, notes and the
OneDrive link come from its Documents sheet; the stages (and which count as
signed off) and the milestone order come from its Lists sheet.

Columns are found by their header text, so moving columns around in Excel is fine.
"""
from __future__ import annotations

import datetime as dt
import os
import threading
from pathlib import Path

REGISTER_NAME = "DocHub.xlsx"

_lock = threading.Lock()
_cache: dict = {}

HEADERS = {
    "id": ("document id", "id", "doc id"),
    "model": ("model",),
    "milestone": ("milestone",),
    "variant": ("variant",),
    "name": ("document name", "document", "name"),
    "link": ("onedrive link", "link", "url", "sharepoint link"),
    "status": ("sign-off status", "status", "sign off status", "stage"),
    "owner": ("owner", "responsible"),
    "notes": ("notes", "remarks", "comment", "comments"),
}


def _text(v) -> str:
    return "" if v is None else str(v).strip()


def locate(settings_root: Path, value: str | None) -> Path:
    """Where the register is: the 'Register workbook' setting, else DocHub.xlsx next to the settings."""
    value = (value or REGISTER_NAME).strip().strip('"')
    value = os.path.expandvars(os.path.expanduser(value))
    p = Path(value)
    if not p.is_absolute():
        p = Path(settings_root) / p
    return Path(os.path.abspath(p))


def _header_map(row) -> dict:
    found = {}
    for i, cell in enumerate(row):
        t = _text(cell).lower()
        for key, names in HEADERS.items():
            if key not in found and t in names:
                found[key] = i
    return found


def parse(path: Path) -> dict:
    from openpyxl import load_workbook

    out = {"file": str(path), "docs": [], "statuses": [], "milestoneOrder": [], "errors": []}
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        sheets = {n.lower(): n for n in wb.sheetnames}
        if "documents" not in sheets:
            out["errors"].append(f"{path.name} has no 'Documents' sheet.")
            return out
        rows = wb[sheets["documents"]].iter_rows(values_only=True)
        cols = None
        for _ in range(15):                      # header row is within the first rows
            row = next(rows, None)
            if row is None:
                break
            m = _header_map(row)
            if "name" in m and ("status" in m or "model" in m):
                cols = m
                break
        if cols is None:
            out["errors"].append(f"Could not find the header row (with 'Document name') on {path.name} › Documents.")
            return out
        for n, row in enumerate(rows, start=1):
            get = lambda k: _text(row[cols[k]]) if k in cols and cols[k] < len(row) else ""  # noqa: E731
            name = get("name")
            if not name:
                continue
            out["docs"].append({"row": n, "id": get("id") or f"row-{n}", "model": get("model"),
                                "milestone": get("milestone"), "variant": get("variant"), "name": name,
                                "link": get("link"), "status": get("status"), "owner": get("owner"),
                                "notes": get("notes")})
        if "lists" in sheets:
            ws = wb[sheets["lists"]]
            for i, row in enumerate(ws.iter_rows(min_row=2, max_row=40, max_col=8, values_only=True), start=2):
                if i <= 11 and row and _text(row[0]):
                    out["statuses"].append({"name": _text(row[0]),
                                            "signedOff": _text(row[1] if len(row) > 1 else "").lower() in
                                            ("yes", "y", "true", "1", "x")})
                if 3 <= i <= 22 and len(row) > 7 and _text(row[7]):
                    out["milestoneOrder"].append(_text(row[7]))
    finally:
        wb.close()
    return out


def load(path: Path) -> dict | None:
    """The register's content (cached until the file changes), or None when there is no register."""
    try:
        st = path.stat()
    except OSError:
        return None
    key = (str(path), st.st_mtime_ns, st.st_size)
    with _lock:
        if key in _cache:
            return _cache[key]
    try:
        data = parse(path)
    except Exception as exc:  # noqa: BLE001 - a half-saved / locked file must not stop DocHub
        data = {"file": str(path), "docs": [], "statuses": [], "milestoneOrder": [],
                "errors": [f"Could not read {path.name}: {exc}"]}
    data["modified"] = dt.datetime.fromtimestamp(st.st_mtime).astimezone().isoformat(timespec="seconds")
    with _lock:
        _cache.clear()
        _cache[key] = data
    return data
