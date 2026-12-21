"""Folder tree, revision history and activity log — safe for many users.

DocHub can run on every team member's own PC, all pointing at the same
OneDrive / SharePoint folder that OneDrive keeps in sync. So nothing here is
ever written by two people: every event is its own small file, and reading a
document never writes anything.

    ROOT/<Model>/<Milestone>/<Variant>/<document>.xlsx        live documents
    ROOT/.dochub/docs/<id>/path.txt                           which document
    ROOT/.dochub/docs/<id>/revs/<stamp>_<user>_<rand>.json    one file per revision
    ROOT/.dochub/docs/<id>/<stamp>_<user>_<rand>.xlsx         snapshot of that revision
    ROOT/.dochub/docs/<id>/status/<stamp>_….json              sign-off status changes
    ROOT/.dochub/docs/<id>/presence/<user>_<client>.json      "who has this open" heartbeats
    ROOT/.dochub/activity/<yyyy-mm>/<stamp>_….json            global activity feed
    ROOT/.dochub/app/                                         the app itself (optional)

Every revision stores who, when, a note, and the exact list of changed cells
(old -> new). Revision numbers are positions in time order, so they never clash.
Older single-file history (revisions.json, meta.json, activity.jsonl) is still read.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import os
import re
import secrets
import shutil
import tempfile
import threading
import zipfile
from pathlib import Path

from openpyxl import load_workbook

from . import excel_reader, excel_writer

DOC_EXTS = (".xlsx", ".xlsm")
LEGACY_EXTS = (".xls", ".xlsb")
ALL_EXTS = DOC_EXTS + LEGACY_EXTS
STATUSES = ["Draft", "In Review", "Approved", "Released"]
META_DIR = ".dochub"

_lock = threading.RLock()
_core_cache: dict = {}


class Conflict(Exception):
    def __init__(self, latest):
        super().__init__("Document was changed by someone else")
        self.latest = latest


class FileLocked(Exception):
    pass


class DocError(Exception):
    """A document that cannot be opened, with a user-facing explanation."""

    def __init__(self, code: str, message: str, hint: str = ""):
        super().__init__(message)
        self.code, self.message, self.hint = code, message, hint


OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def check_readable(f: Path):
    """Raise DocError with a clear explanation when *f* is not a readable .xlsx."""
    try:
        with open(f, "rb") as fh:
            head = fh.read(8)
            blob = head + fh.read(4 << 20) if head == OLE_MAGIC else head
    except PermissionError:
        raise DocError("locked", "The file could not be read — it is locked by another program.",
                       "Close it in Excel (or wait for OneDrive to finish syncing) and try again.")
    except OSError as exc:
        raise DocError("unreadable", f"The file could not be read: {exc}",
                       "If it lives in OneDrive, make sure it is available offline (right-click → Always keep on this device).")
    suffix = f.suffix.lower()
    if head == OLE_MAGIC:
        if "EncryptedPackage".encode("utf-16-le") in blob:
            raise DocError("encrypted", "This workbook is encrypted — it is protected by a password or a "
                           "Microsoft sensitivity label (e.g. 'Confidential' with encryption).",
                           "Open it in Excel, remove the password / change the label to one without encryption, "
                           "save, and open it here again.")
        raise DocError("legacy", "This is an old-format Excel 97-2003 (.xls) workbook.",
                       "Use 'Convert to .xlsx' below, or open it in Excel and Save As → Excel Workbook (*.xlsx).")
    if suffix == ".xlsb":
        raise DocError("legacy", "This is an Excel Binary (.xlsb) workbook, which cannot be edited on the web.",
                       "Use 'Convert to .xlsx' below, or open it in Excel and Save As → Excel Workbook (*.xlsx).")
    if head[:2] != b"PK":
        raise DocError("corrupt", "This file is not a valid Excel workbook (it may be damaged or still downloading).",
                       "Open it in Excel to check it, then save it again.")
    if suffix == ".xls":
        raise DocError("legacy", "This file has an .xls extension.",
                       "Rename or Save As .xlsx in Excel, then open it here.")


def now_iso() -> str:
    return dt.datetime.now().astimezone().isoformat(timespec="seconds")


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


def _stamp() -> str:
    return dt.datetime.now(dt.timezone.utc).strftime("%Y%m%dT%H%M%S%fZ")


def _slug(text) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "-", str(text or "")).strip("-")[:40] or "unknown"


def _ts(iso) -> float:
    try:
        return dt.datetime.fromisoformat(str(iso)).timestamp()
    except (TypeError, ValueError):
        return 0.0


def _event_id(user) -> str:
    return f"{_stamp()}_{_slug(user)}_{secrets.token_hex(3)}"


_sha_cache: dict = {}


def file_sha(path: Path) -> str:
    st = path.stat()
    key = (str(path), st.st_mtime_ns, st.st_size)
    hit = _sha_cache.get(key)
    if hit is None:
        hit = _sha_cache[key] = sha256(path)
        if len(_sha_cache) > 5000:
            _sha_cache.clear()
    return hit


def is_placeholder(st) -> bool:
    """True for OneDrive 'online-only' files: reading them would download them."""
    attrs = getattr(st, "st_file_attributes", 0) or 0
    return bool(attrs & (0x1000 | 0x40000 | 0x400000))  # OFFLINE | RECALL_ON_OPEN | RECALL_ON_DATA_ACCESS


PRESENCE_SECONDS = 180


def _visible(name: str) -> bool:
    return not (name.startswith(".") or name.startswith("~$") or name.startswith("__"))


class Store:
    # Set from DocHub Settings.xlsx by the app on every request.
    default_status = "Draft"
    statuses = STATUSES

    def __init__(self, root: str):
        # abspath (not resolve) so junctions / OneDrive folders / mapped drives
        # inside the root are treated as part of it.
        self.root = Path(os.path.abspath(root))
        self.root.mkdir(parents=True, exist_ok=True)
        self.meta_root = self.root / META_DIR
        (self.meta_root / "docs").mkdir(parents=True, exist_ok=True)

    # ------------------------------------------------------------------ paths
    def resolve(self, rel: str) -> Path:
        rel = (rel or "").replace("\\", "/").strip("/")
        parts = [x for x in rel.split("/") if x not in ("", ".")]
        if any(x == ".." or ":" in x for x in parts):
            raise PermissionError("Path escapes the document root")
        if any(x.startswith(".") for x in parts):
            raise PermissionError("Hidden paths are not accessible")
        return self.root.joinpath(*parts) if parts else self.root

    def rel(self, p: Path) -> str:
        return Path(os.path.abspath(p)).relative_to(self.root).as_posix()

    def _doc_dir_path(self, rel: str) -> Path:
        # Short, fixed-length folder per document: avoids the 260-character
        # Windows path limit with long file / folder names.
        key = hashlib.sha1(rel.encode("utf-8")).hexdigest()[:20]
        return self.meta_root / "docs" / key

    def doc_dir(self, rel: str) -> Path:
        d = self._doc_dir_path(rel)
        if not d.exists():
            d.mkdir(parents=True, exist_ok=True)
            (d / "path.txt").write_text(rel, encoding="utf-8")
        return d

    # ------------------------------------------------------------------- tree
    def _subdirs(self, p: Path):
        try:
            return sorted((d for d in p.iterdir() if _visible(d.name) and d.is_dir()), key=lambda d: d.name.lower())
        except OSError:
            return []

    def _docs(self, p: Path, recursive=False, _depth=0):
        """Excel files in *p* (and, for variants, its sub-folders)."""
        out = []
        try:
            entries = sorted(p.iterdir(), key=lambda e: e.name.lower())
        except OSError:
            return out
        for e in entries:
            if not _visible(e.name):
                continue
            try:
                if e.is_file() and e.suffix.lower() in ALL_EXTS and e.name.lower() != "dochub settings.xlsx":
                    out.append(e)
                elif recursive and _depth < 6 and e.is_dir():
                    out.extend(self._docs(e, True, _depth + 1))
            except OSError:
                continue
        return out

    def _core_props(self, f: Path, mtime: float) -> dict:
        key = (str(f), mtime)
        hit = _core_cache.get(key)
        if hit is None:
            try:
                with zipfile.ZipFile(f) as z:
                    hit = excel_writer.read_core(z)
            except Exception:
                hit = {}
            _core_cache[key] = hit
            if len(_core_cache) > 5000:
                _core_cache.clear()
        return hit

    def doc_summary(self, f: Path, base: Path) -> dict:
        rel = self.rel(f)
        try:
            st = f.stat()
            size, mtime, online_only = st.st_size, st.st_mtime, is_placeholder(st)
        except OSError:
            size, mtime, online_only = 0, 0, False
        revs = self._read_revisions(rel)
        last = revs[-1] if revs else None
        sub = f.parent.relative_to(base).as_posix() if f.parent != base else ""
        modified = dt.datetime.fromtimestamp(mtime).astimezone()
        # Who edited last: DocHub's history if it is up to date with the file,
        # otherwise the "Last Modified By" that Excel stores inside the file
        # (not read for online-only OneDrive files, which would download them).
        changed_since = last is None or mtime > _ts(last["time"]) + 120
        if not changed_since and last["user"] != "System":
            edited_by, edited_at = last["user"], last["time"]
        else:
            core = self._core_props(f, mtime) if f.suffix.lower() in DOC_EXTS and not online_only else {}
            edited_by = core.get("lastModifiedBy") or core.get("creator") or "—"
            edited_at = modified.isoformat(timespec="seconds")
        rev = (last["rev"] + (1 if changed_since else 0)) if last else 0
        return {
            "name": f.stem,
            "file": f.name,
            "folder": "" if sub == "." else sub,
            "path": rel,
            "format": f.suffix.lower().lstrip("."),
            "supported": f.suffix.lower() in DOC_EXTS,
            "size": size,
            "modified": modified.isoformat(timespec="seconds"),
            "editedAt": edited_at,
            "editedBy": edited_by,
            "rev": rev,
            "revisions": len(revs),
            "lastUser": last["user"] if last else None,
            "lastNote": last.get("note") if last else None,
            "status": self._status(rel),
        }

    def tree(self) -> dict:
        models = []
        for m in self._subdirs(self.root):
            milestones = []
            for ms in self._subdirs(m):
                variants = []
                for v in self._subdirs(ms):
                    variants.append({"name": v.name,
                                     "documents": [self.doc_summary(f, v) for f in self._docs(v, recursive=True)]})
                milestones.append({"name": ms.name, "variants": variants,
                                   "documents": [self.doc_summary(f, ms) for f in self._docs(ms)]})
            models.append({"name": m.name, "milestones": milestones,
                           "documents": [self.doc_summary(f, m) for f in self._docs(m)]})
        return {"root": str(self.root), "models": models, "statuses": STATUSES,
                "rootDocuments": [self.doc_summary(f, self.root) for f in self._docs(self.root)]}

    def all_docs(self, supported_only=True):
        found = list(self._docs(self.root))
        for m in self._subdirs(self.root):
            found += self._docs(m)
            for ms in self._subdirs(m):
                found += self._docs(ms)
                for v in self._subdirs(ms):
                    found += self._docs(v, recursive=True)
        return [f for f in found if not supported_only or f.suffix.lower() in DOC_EXTS]

    # --------------------------------------------------------------- metadata
    def _read_json(self, p: Path, default):
        try:
            with open(p, encoding="utf-8") as fh:
                return json.load(fh)
        except (OSError, ValueError):
            return default

    def _write_json(self, p: Path, data):
        p.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp = tempfile.mkstemp(dir=p.parent, prefix=".", suffix=".tmp")
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            json.dump(data, fh, indent=1, ensure_ascii=False)
        os.replace(tmp, p)

    def _read_revisions(self, rel: str) -> list:
        """All recorded revisions of a document, oldest first, numbered 0, 1, 2…"""
        d = self._doc_dir_path(rel)
        recs = []
        for r in self._read_json(d / "revisions.json", []):      # older single-file history
            r = dict(r)
            r.setdefault("id", f"legacy-{int(r.get('rev', 0)):04d}")
            recs.append(r)
        rd = d / "revs"
        if rd.is_dir():
            for f in rd.glob("*.json"):
                r = self._read_json(f, None)
                if isinstance(r, dict) and r.get("time") and r.get("file"):
                    recs.append(r)
        recs.sort(key=lambda r: (_ts(r.get("time")), r.get("id", "")))
        # A colleague's save can reach this PC (via OneDrive) before their history
        # file does; it is then briefly recorded as an outside change. Once the real
        # record arrives, the duplicate is dropped.
        real = {r.get("sha") for r in recs if r.get("kind") != "external"}
        recs = [r for r in recs if not (r.get("kind") == "external" and r.get("sha") in real)]
        for i, r in enumerate(recs):
            r["rev"] = i
        return recs

    def _status(self, rel: str) -> str:
        d = self._doc_dir_path(rel)
        best = ((-1.0, ""), self._read_json(d / "meta.json", {}).get("status", self.default_status))
        sd = d / "status"
        if sd.is_dir():
            for f in sd.glob("*.json"):
                e = self._read_json(f, None)
                key = (_ts(e.get("time")) if isinstance(e, dict) else 0, f.name)  # name = µs UTC stamp
                if isinstance(e, dict) and e.get("status") and key >= best[0]:
                    best = (key, e["status"])
        return best[1]

    def log_activity(self, entry: dict):
        folder = self.meta_root / "activity" / dt.date.today().strftime("%Y-%m")
        self._write_json(folder / f"{_event_id(entry.get('user'))}.json", entry)

    def activity(self, limit=None) -> list:
        items = []
        try:
            with open(self.meta_root / "activity.jsonl", encoding="utf-8") as fh:   # older history
                for line in fh:
                    try:
                        items.append(json.loads(line))
                    except ValueError:
                        pass
        except OSError:
            pass
        ad = self.meta_root / "activity"
        if ad.is_dir():
            for f in ad.rglob("*.json"):
                e = self._read_json(f, None)
                if isinstance(e, dict) and e.get("time"):
                    e["id"] = f.stem                      # µs UTC stamp: orders events within a second
                    items.append(e)
        real = {(a.get("path"), a.get("sha")) for a in items if a.get("action") != "external" and a.get("sha")}
        items = [a for a in items if not (a.get("action") == "external" and (a.get("path"), a.get("sha")) in real)]
        items.sort(key=lambda a: (_ts(a.get("time")), a.get("id", "")), reverse=True)
        return items[:limit] if limit else items

    # --------------------------------------------------------------- revisions
    def _snapshot(self, rel: str, rid: str, src: Path) -> str:
        name = f"{rid}{src.suffix.lower()}"
        shutil.copy2(src, self.doc_dir(rel) / name)
        return name

    def _write_record(self, rel: str, rec: dict):
        self._write_json(self.doc_dir(rel) / "revs" / f"{rec['id']}.json", rec)

    def _outside_editor(self, f: Path) -> str:
        try:
            st = f.stat()
            core = {} if is_placeholder(st) else self._core_props(f, st.st_mtime)
        except OSError:
            core = {}
        return core.get("lastModifiedBy") or "Outside DocHub"

    def _pending(self, rel: str, f: Path, revs: list, with_diff: bool):
        """The live file's state when it differs from the last recorded revision
        (edited in Excel, or by a colleague whose history has not synced yet).
        Shown as a revision but only written down at the next save."""
        sha = file_sha(f)
        if revs and sha in {r.get("sha") for r in revs}:
            return None
        st = f.stat()
        rec = {"id": "pending", "rev": revs[-1]["rev"] + 1 if revs else 0, "pending": True, "sha": sha,
               "time": dt.datetime.fromtimestamp(st.st_mtime).astimezone().isoformat(timespec="seconds"),
               "user": self._outside_editor(f), "changes": [], "file": None}
        if revs:
            rec.update(kind="external", note="Changed outside DocHub (in Excel, or by a colleague whose "
                                             "DocHub history has not synced yet)")
            if with_diff:
                try:
                    rec["changes"] = diff_files(self._doc_dir_path(rel) / revs[-1]["file"], f)
                except Exception:
                    rec["changes"] = []
        else:
            rec.update(kind="import", note="Current version — DocHub records changes from the first save")
        return rec

    def _record_pending(self, rel: str, f: Path, user: str) -> list:
        """Before writing a new revision, write down the state it starts from."""
        revs = self._read_revisions(rel)
        pend = self._pending(rel, f, revs, with_diff=True)
        if pend:
            rid = _event_id(pend["user"])
            rec = {k: v for k, v in pend.items() if k not in ("pending", "rev")}
            rec.update(id=rid, file=self._snapshot(rel, rid, f), recordedBy=user)
            if rec["kind"] == "import":
                rec.update(user="System", time=now_iso(), note="Document imported into DocHub")
            self._write_record(rel, rec)
            if rec["kind"] == "external":
                self.log_activity({"time": now_iso(), "user": rec["user"], "path": rel, "action": "external",
                                   "count": len(rec["changes"]), "sha": rec["sha"]})
            revs = self._read_revisions(rel)
        return revs

    def revisions(self, rel: str) -> list:
        f = self.resolve(rel)
        revs = self._read_revisions(rel)
        pend = self._pending(rel, f, revs, with_diff=True) if f.is_file() else None
        return revs + ([pend] if pend else [])

    def revision_file(self, rel: str, rev: int) -> Path:
        for r in self._read_revisions(rel):
            if r["rev"] == rev:
                return self._doc_dir_path(rel) / r["file"]
        f = self.resolve(rel)
        pend = self._pending(rel, f, self._read_revisions(rel), with_diff=False)
        if pend and pend["rev"] == rev:
            return f
        raise KeyError(f"Revision {rev} not found")

    def _latest(self, rel: str, f: Path) -> dict:
        revs = self._read_revisions(rel)
        pend = self._pending(rel, f, revs, with_diff=False)
        last = pend or revs[-1]
        return {"rev": last["rev"], "user": last["user"], "time": last["time"], "note": last.get("note"),
                "sha": file_sha(f), "count": len(revs) + (1 if pend else 0)}

    # ----------------------------------------------------------------- reading
    def load(self, rel: str, rev: int | None = None) -> dict:
        """Read a document. Never writes anything (many people may be reading)."""
        live = self.resolve(rel)
        if not live.is_file():
            raise FileNotFoundError(rel)
        check_readable(live)
        f = live if rev is None else self.revision_file(rel, rev)
        st = f.stat()
        try:
            model = excel_reader.read_workbook(str(f), cache_key=(str(f), st.st_mtime, st.st_size))
        except DocError:
            raise
        except Exception as exc:
            raise DocError("parse", f"The workbook could not be read ({type(exc).__name__}: {exc}).",
                           "Please send this message to the DocHub maintainer together with the file name.") from exc
        latest = self._latest(rel, live)
        return {
            **model,
            "path": rel,
            "name": Path(rel).stem,
            "file": Path(rel).name,
            "rev": latest["rev"],
            "sha": latest["sha"],
            "viewingRev": rev,
            "lastUser": latest["user"],
            "lastTime": latest["time"],
            "status": self._status(rel),
            "revisions": latest["count"],
        }

    # ----------------------------------------------------------------- writing
    def _typed_edits(self, f: Path, edits: dict):
        """Validate + coerce {sheet: {"r,c": text}} using the original cells."""
        wb = load_workbook(f, data_only=False)
        typed, changes = {}, {}
        try:
            for sheet, cells in (edits or {}).items():
                if sheet not in wb.sheetnames:
                    raise KeyError(f"Unknown sheet '{sheet}'")
                ws = wb[sheet]
                for key, text in cells.items():
                    r, c = (int(x) for x in key.split(","))
                    if r < 1 or c < 1:
                        continue
                    cell = ws._cells.get((r, c))
                    if cell is not None and cell.__class__.__name__ == "MergedCell":
                        continue  # hidden part of a merged range — Excel ignores it too
                    orig = cell.value if cell is not None else None
                    fmt = cell.number_format if cell is not None else "General"
                    old_text = excel_reader.edit_text(orig, fmt)
                    new_text = "" if text is None else str(text)
                    if new_text == old_text:
                        continue
                    typed.setdefault(sheet, {})[(r, c)] = excel_writer.coerce(new_text, orig, fmt)
                    changes.setdefault(sheet, []).append((r, c, old_text, new_text))
        finally:
            wb.close()
        flat = [{"sheet": s, "cell": f"{excel_reader.get_column_letter(c)}{r}", "r": r, "c": c,
                 "old": o, "new": n} for s, lst in changes.items() for (r, c, o, n) in lst]
        return typed, flat

    def render_with_edits(self, rel: str, edits: dict) -> bytes:
        f = self.resolve(rel)
        typed, _ = self._typed_edits(f, edits)
        return excel_writer.apply_edits(f.read_bytes(), typed)

    def _check_base(self, rel: str, f: Path, base_rev, base_sha):
        """Someone (here, in Excel, or on another PC via OneDrive) changed the file
        since this user opened it."""
        latest = self._latest(rel, f)
        if base_sha is not None and base_sha != latest["sha"]:
            raise Conflict(latest)
        if base_sha is None and base_rev is not None and base_rev != latest["rev"]:
            raise Conflict(latest)

    def _replace(self, f: Path, data: bytes):
        tmp = f.with_name(f".{f.name}.{secrets.token_hex(3)}.dochub.tmp")
        tmp.write_bytes(data)
        try:
            os.replace(tmp, f)
        except PermissionError as exc:
            tmp.unlink(missing_ok=True)
            raise FileLocked("The Excel file is open or locked (in Excel, or OneDrive is syncing it). "
                             "Close it in Excel / wait a moment and save again.") from exc

    def save(self, rel: str, edits: dict, user: str, note: str, base_rev: int | None = None,
             base_sha: str | None = None) -> dict:
        user = user or "Unknown"
        with _lock:
            f = self.resolve(rel)
            self._check_base(rel, f, base_rev, base_sha)
            typed, changes = self._typed_edits(f, edits)
            if not changes:
                return {"saved": False, "rev": self._latest(rel, f)["rev"], "changes": []}
            self._record_pending(rel, f, user)
            self._replace(f, excel_writer.apply_edits(f.read_bytes(), typed, user))
            rid = _event_id(user)
            rec = {"id": rid, "time": now_iso(), "user": user, "kind": "edit", "note": (note or "").strip(),
                   "changes": changes, "file": self._snapshot(rel, rid, f), "sha": file_sha(f)}
            self._write_record(rel, rec)
            rev = self._read_revisions(rel)[-1]["rev"]
            self.log_activity({"time": rec["time"], "user": user, "path": rel, "action": "edit", "rev": rev,
                               "count": len(changes), "note": rec["note"], "sha": rec["sha"]})
            return {"saved": True, "rev": rev, "sha": rec["sha"], "changes": changes}

    def restore(self, rel: str, rev: int, user: str) -> dict:
        user = user or "Unknown"
        with _lock:
            f = self.resolve(rel)
            src = self.revision_file(rel, rev)
            if src == f:
                return {"rev": self._latest(rel, f)["rev"]}
            self._record_pending(rel, f, user)
            changes = diff_files(f, src)
            self._replace(f, src.read_bytes())
            rid = _event_id(user)
            rec = {"id": rid, "time": now_iso(), "user": user, "kind": "restore", "note": f"Restored revision {rev}",
                   "changes": changes, "file": self._snapshot(rel, rid, f), "sha": file_sha(f)}
            self._write_record(rel, rec)
            new_rev = self._read_revisions(rel)[-1]["rev"]
            self.log_activity({"time": rec["time"], "user": user, "path": rel, "action": "restore", "rev": new_rev,
                               "count": len(changes), "note": rec["note"], "sha": rec["sha"]})
            return {"rev": new_rev}

    def status_events(self) -> list:
        """Every sign-off status change, oldest first: {time, path, from, to, user}."""
        out = []
        docs = self.meta_root / "docs"
        if not docs.is_dir():
            return out
        for d in docs.iterdir():
            sd = d / "status"
            if not sd.is_dir():
                continue
            try:
                rel = (d / "path.txt").read_text(encoding="utf-8").strip()
            except OSError:
                continue
            for f in sd.glob("*.json"):
                e = self._read_json(f, None)
                if isinstance(e, dict) and e.get("status"):
                    out.append({"time": e.get("time"), "path": rel, "from": e.get("from"), "to": e["status"],
                                "user": e.get("user"), "id": f.stem})
        out.sort(key=lambda e: (_ts(e["time"]), e["id"]))
        return out

    def set_status(self, rel: str, status: str, user: str):
        if status not in self.statuses:
            raise ValueError(f"Unknown status '{status}' — statuses are set in DocHub Settings.xlsx")
        self.resolve(rel)
        old = self._status(rel)
        if old == status:
            return
        user = user or "Unknown"
        self._write_json(self.doc_dir(rel) / "status" / f"{_event_id(user)}.json",
                         {"status": status, "user": user, "time": now_iso(), "from": old})
        self.log_activity({"time": now_iso(), "user": user, "path": rel, "action": "status",
                           "note": f"{old} → {status}"})

    # ------------------------------------------------------------- presence
    def presence_ping(self, rel: str, user: str, client: str, dirty: bool):
        self.resolve(rel)
        name = f"{_slug(user)}_{_slug(client)[:16]}.json"
        self._write_json(self.doc_dir(rel) / "presence" / name,
                         {"user": user or "Someone", "client": client, "dirty": bool(dirty), "time": now_iso()})

    def presence_leave(self, rel: str, user: str, client: str):
        p = self._doc_dir_path(rel) / "presence" / f"{_slug(user)}_{_slug(client)[:16]}.json"
        try:
            p.unlink()
        except OSError:
            pass

    def presence(self, rel: str, exclude_client: str | None = None) -> list:
        d = self._doc_dir_path(rel) / "presence"
        now, out = dt.datetime.now().timestamp(), []
        if d.is_dir():
            for f in d.glob("*.json"):
                e = self._read_json(f, None)
                if (isinstance(e, dict) and e.get("client") != exclude_client
                        and now - _ts(e.get("time")) < PRESENCE_SECONDS):
                    out.append({"user": e.get("user"), "dirty": bool(e.get("dirty")), "time": e.get("time")})
        return sorted(out, key=lambda e: e["user"] or "")

    # ------------------------------------------------------- legacy formats
    def convert_legacy(self, rel: str, user: str) -> str:
        """Create an .xlsx copy of an .xls/.xlsb file next to it (original kept)."""
        src = self.resolve(rel)
        if not src.is_file():
            raise FileNotFoundError(rel)
        target = src.with_suffix(".xlsx")
        if target.exists():
            raise FileExistsError(f"'{target.name}' already exists in this folder — open that file instead.")
        convert_with_excel_or_libreoffice(src, target)
        new_rel = self.rel(target)
        self.log_activity({"time": now_iso(), "user": user or "Unknown", "path": new_rel, "action": "upload",
                           "note": f"Converted from {src.name}"})
        return new_rel

    # --------------------------------------------------------------- folders
    def make_folder(self, parent: str, name: str, user: str) -> str:
        name = (name or "").strip()
        if not name or any(ch in name for ch in '<>:"/\\|?*') or name.startswith("."):
            raise ValueError("Invalid folder name")
        p = self.resolve(parent) / name
        depth = len(Path(self.rel(p)).parts)
        if depth > 3:
            raise ValueError("Folders are limited to Model / Milestone / Variant")
        p.mkdir(parents=False, exist_ok=True)
        self.log_activity({"time": now_iso(), "user": user or "Unknown", "path": self.rel(p), "action": "folder"})
        return self.rel(p)

    def add_document(self, folder: str, filename: str, data: bytes, user: str) -> str:
        filename = Path(filename).name
        if not filename.lower().endswith(DOC_EXTS):
            raise ValueError("Only .xlsx / .xlsm files are supported")
        d = self.resolve(folder)
        if len(Path(self.rel(d)).parts) != 3:
            raise ValueError("Documents must be placed inside a Variant folder")
        target = d / filename
        if target.exists():
            raise FileExistsError(f"'{filename}' already exists in this variant")
        load_workbook(io_bytes(data)).close()  # validate it is a real workbook
        target.write_bytes(data)
        rel = self.rel(target)
        self.log_activity({"time": now_iso(), "user": user or "Unknown", "path": rel, "action": "upload"})
        return rel

    def copy_document(self, rel: str, folder: str, new_name: str | None, user: str) -> str:
        src = self.resolve(rel)
        name = (new_name or src.stem).strip() + src.suffix
        return self.add_document(folder, name, src.read_bytes(), user)


def io_bytes(data: bytes):
    import io
    return io.BytesIO(data)


def diff_files(old: Path, new: Path) -> list:
    a = excel_reader.cell_values(str(old))
    b = excel_reader.cell_values(str(new))
    out = []
    for sheet in list(dict.fromkeys(list(a) + list(b))):
        va, vb = a.get(sheet, {}), b.get(sheet, {})
        keys = set(va) | set(vb)
        for key in sorted(keys, key=lambda k: tuple(int(x) for x in k.split(","))):
            if va.get(key, "") != vb.get(key, ""):
                r, c = (int(x) for x in key.split(","))
                out.append({"sheet": sheet, "cell": f"{excel_reader.get_column_letter(c)}{r}", "r": r, "c": c,
                            "old": va.get(key, ""), "new": vb.get(key, "")})
    return out


def convert_with_excel_or_libreoffice(src: Path, target: Path):
    """Use Microsoft Excel (via COM, Windows) or LibreOffice to save *src* as .xlsx."""
    errors = []
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError:
        errors.append("Microsoft Excel automation is not available (pywin32 is not installed).")
    else:
        pythoncom.CoInitialize()
        excel = None
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            wb = excel.Workbooks.Open(str(src), UpdateLinks=0, ReadOnly=True)
            try:
                wb.SaveAs(str(target), FileFormat=51)  # 51 = xlOpenXMLWorkbook (.xlsx)
            finally:
                wb.Close(SaveChanges=False)
            return
        except Exception as exc:
            errors.append(f"Excel could not convert the file: {exc}")
        finally:
            if excel is not None:
                try:
                    excel.Quit()
                except Exception:
                    pass
            pythoncom.CoUninitialize()
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    for cand in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                 r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if not soffice and os.path.exists(cand):
            soffice = cand
    if soffice:
        import subprocess
        with tempfile.TemporaryDirectory() as tmp:
            res = subprocess.run([soffice, "--headless", "--convert-to", "xlsx", "--outdir", tmp, str(src)],
                                 capture_output=True, timeout=180)
            out = Path(tmp) / (src.stem + ".xlsx")
            if out.exists():
                shutil.move(str(out), target)
                return
            errors.append("LibreOffice could not convert the file: " + res.stderr.decode(errors="ignore")[:200])
    else:
        errors.append("LibreOffice is not installed.")
    raise DocError("convert", "Automatic conversion is not available on this server.",
                   "Open the file in Excel and use Save As → Excel Workbook (*.xlsx). Details: " + " ".join(errors))
