from __future__ import annotations

import datetime as dt
import io
import os
from collections import Counter
from pathlib import Path
from urllib.parse import quote

from flask import Flask, jsonify, request, send_file, send_from_directory

import logging
import traceback

from werkzeug.exceptions import HTTPException

from . import register as reg
from . import settings as cfg
from .excel_writer import EditError
from .settings_template import create_settings
from .storage import Conflict, DocError, FileLocked, Store

log = logging.getLogger("dochub")

STATIC = Path(__file__).resolve().parent.parent / "static"

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _decorate(tree: dict, s: dict) -> dict:
    """Display names, order and visibility from DocHub Settings.xlsx."""
    def node(level, n):
        m = cfg.label(s, level, n["name"])
        return {**n, "label": m["label"], "order": m["order"], "show": m["show"],
                "mapped": m.get("mapped", True), "target": m.get("target"), "description": m.get("description", "")}

    def sort(items):
        return sorted((x for x in items if x["show"]), key=lambda x: (x["order"], x["label"].lower()))

    models = []
    for m in tree["models"]:
        mm = node("models", m)
        ms_list = []
        for ms in m["milestones"]:
            nms = node("milestones", ms)
            nms["variants"] = sort(node("variants", v) for v in ms["variants"])
            ms_list.append(nms)
        mm["milestones"] = sort(ms_list)
        models.append(mm)
    return {**tree, "models": sort(models), "statuses": [x["name"] for x in s["statuses"]],
            "statusConfig": s["statuses"], "title": s["title"], "organisation": s["organisation"]}


def create_app(root: str) -> Flask:
    app = Flask(__name__, static_folder=None)
    app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024
    settings_root = Path(os.path.abspath(root))
    docs_root = cfg.documents_folder(settings_root)
    startup_errors = []
    if not docs_root.is_dir():
        startup_errors.append(f"The documents folder in {cfg.SETTINGS_NAME} was not found: {docs_root}. "
                              f"Using {settings_root} instead.")
        docs_root = settings_root
    store = Store(str(docs_root))
    app.store = store
    app.settings_root = settings_root

    def register():
        """(register content or None, its path) — DocHub.xlsx, the hand-filled register."""
        p = reg.locate(settings_root, cfg.load(settings_root).get("register"))
        return (reg.load(p) if p.is_file() else None), p

    def settings() -> dict:
        s = cfg.load(settings_root)
        rd, _ = register()
        if rd and rd["statuses"]:
            # stages (and which count as signed off) come from the register's Lists sheet;
            # colours / descriptions from DocHub Settings.xlsx when it names the same stage
            known = {x["name"].lower(): x for x in s["statuses"]}
            ramp = [x["color"] for x in cfg.DEFAULT_STATUSES]
            merged = []
            for i, st in enumerate(rd["statuses"]):
                k = known.get(st["name"].lower(), {})
                merged.append({"name": st["name"], "order": i + 1, "signedOff": st["signedOff"],
                               "color": k.get("color") or ramp[min(i, len(ramp) - 1)],
                               "description": k.get("description", "")})
            s = {**s, "statuses": merged}
        store.default_status = s["statuses"][0]["name"]
        store.statuses = [x["name"] for x in s["statuses"]]
        return s

    def _match_local(row, by_stem):
        """The actual Excel file behind a register row, if it is in the synced folder."""
        parts = [p for p in (row["model"], row["milestone"], row["variant"]) if p]
        for ext in (".xlsx", ".xlsm"):
            f = store.root.joinpath(*parts, row["name"] + ext) if parts else store.root / (row["name"] + ext)
            if f.is_file():
                return f
        hits = by_stem.get(row["name"].lower(), [])
        if len(hits) == 1:
            return hits[0]
        if row["link"]:
            from urllib.parse import unquote
            stem = unquote(row["link"].split("?")[0].rstrip("/").rsplit("/", 1)[-1]).rsplit(".", 1)[0].lower()
            hits = by_stem.get(stem, [])
            if len(hits) == 1:
                return hits[0]
        return None

    def register_tree(rd, s) -> dict:
        """The folder-tree shape (models > milestones > variants > documents) built from the register."""
        by_stem = {}
        for f in store.all_docs():
            by_stem.setdefault(f.stem.lower(), []).append(f)
        first = s["statuses"][0]["name"]
        models, root_docs = {}, []
        for row in rd["docs"]:
            local = _match_local(row, by_stem)
            if local is not None:
                d = store.doc_summary(local, local.parent)
                d["folder"] = ""
            else:
                d = {"file": row["name"] + ".xlsx", "path": "", "format": "xlsx", "supported": True, "size": 0,
                     "modified": "", "editedAt": "", "editedBy": "", "rev": 0, "revisions": 0,
                     "lastUser": None, "lastNote": None, "folder": ""}
            d.update(name=row["name"], status=row["status"] or first, owner=row["owner"], notes=row["notes"],
                     link=row["link"], id=row["id"], local=local is not None, register=True)
            if not row["model"]:
                root_docs.append(d)
                continue
            m = models.setdefault(row["model"], {"name": row["model"], "milestones": {}, "documents": []})
            if not row["milestone"]:
                m["documents"].append(d)
                continue
            ms = m["milestones"].setdefault(row["milestone"], {"name": row["milestone"], "variants": {},
                                                               "documents": []})
            if not row["variant"]:
                ms["documents"].append(d)
                continue
            v = ms["variants"].setdefault(row["variant"], {"name": row["variant"], "documents": []})
            v["documents"].append(d)
        return {"root": str(store.root), "rootDocuments": root_docs, "statuses": [x["name"] for x in s["statuses"]],
                "models": [{**m, "milestones": [{**ms, "variants": list(ms["variants"].values())}
                                                for ms in m["milestones"].values()]} for m in models.values()]}

    def current_tree():
        """(decorated tree, settings, register content or None)."""
        s = settings()
        rd, rpath = register()
        if rd is not None:
            t = _decorate(register_tree(rd, s), s)
            order = {name.lower(): i for i, name in enumerate(rd["milestoneOrder"])}
            if order:   # milestone order typed on the register's Lists sheet
                for m in t["models"]:
                    m["milestones"].sort(key=lambda x: (order.get(x["name"].lower(), 999), x["order"], x["label"]))
            t.update(mode="register", registerFile=str(rpath), registerModified=rd.get("modified"),
                     registerErrors=rd["errors"])
            return t, s, rd
        t = _decorate(store.tree(), s)
        t["mode"] = "folders"
        return t, s, None

    def err(msg, status=400, **extra):
        return jsonify({"error": msg, **extra}), status

    @app.errorhandler(PermissionError)
    def _perm(e):
        return err(str(e), 403)

    @app.errorhandler(FileNotFoundError)
    def _nf(e):
        return err("Not found", 404)

    @app.errorhandler(FileExistsError)
    def _exists(e):
        return err(str(e), 409)

    @app.errorhandler(ValueError)
    def _val(e):
        return err(str(e), 400)

    @app.errorhandler(KeyError)
    def _key(e):
        return err(str(e).strip("'\""), 404)

    @app.errorhandler(FileLocked)
    def _locked(e):
        return err(str(e), 423)

    @app.errorhandler(EditError)
    def _edit(e):
        return err(str(e), 422)

    @app.errorhandler(DocError)
    def _doc(e):
        return err(e.message, 422, code=e.code, hint=e.hint)

    @app.errorhandler(Exception)
    def _any(e):
        if isinstance(e, HTTPException):
            return err(e.description or e.name, e.code or 500)
        tb = traceback.format_exc()
        log.error("Unhandled error on %s %s\n%s", request.method, request.full_path, tb)
        print(tb, flush=True)
        return err(f"Server error: {type(e).__name__}: {e}", 500,
                   detail=tb.strip().splitlines()[-6:])

    # -------------------------------------------------------------- static
    @app.get("/")
    def index():
        return send_from_directory(STATIC, "index.html")

    @app.get("/static/<path:name>")
    def static_files(name):
        resp = send_from_directory(STATIC, name)
        resp.headers["Cache-Control"] = "no-cache"
        return resp

    # ----------------------------------------------------------------- api
    @app.get("/api/tree")
    def tree():
        return jsonify(current_tree()[0])

    @app.get("/api/analytics")
    def analytics():
        """Everything the dashboard plots, as flat lists (aggregated in the browser)."""
        t, s, rd = current_tree()
        docs = []

        def add(d, m=None, ms=None, v=None):
            docs.append({
                "path": d["path"], "name": d["name"], "file": d["file"], "supported": d["supported"],
                "folder": d.get("folder", ""),
                "model": m["name"] if m else "", "modelLabel": m["label"] if m else "(top folder)",
                "milestone": ms["name"] if ms else "", "milestoneLabel": ms["label"] if ms else "(no milestone)",
                "variant": v["name"] if v else "", "variantLabel": v["label"] if v else "(no variant)",
                "type": cfg.doc_type(s, d["file"]), "status": d["status"], "editedAt": d["editedAt"],
                "editedBy": d["editedBy"], "revisions": d["revisions"], "rev": d["rev"],
                "owner": d.get("owner", ""), "notes": d.get("notes", ""), "link": d.get("link", ""),
                "local": d.get("local", True), "id": d.get("id", d["path"]),
            })
        for d in t.get("rootDocuments", []):
            add(d)
        for m in t["models"]:
            for d in m.get("documents", []):
                add(d, m)
            for ms in m["milestones"]:
                for d in ms.get("documents", []):
                    add(d, m, ms)
                for v in ms["variants"]:
                    for d in v["documents"]:
                        add(d, m, ms, v)
        paths = {d["path"] for d in docs if d["path"]}
        edits = [] if rd is not None else [{"time": a["time"], "user": a.get("user"), "path": a.get("path"), "count": a.get("count", 0)}
                 for a in store.activity() if a.get("action") in ("edit", "restore", "external")
                 and a.get("path") in paths]
        status_events = [] if rd is not None else [e for e in store.status_events() if e["path"] in paths]
        milestones = {}
        for m in t["models"]:
            for ms in m["milestones"]:
                milestones.setdefault(ms["name"], {"name": ms["name"], "label": ms["label"], "order": ms["order"],
                                                   "target": ms.get("target")})
        ms_order = {name.lower(): i for i, name in enumerate(rd["milestoneOrder"])} if rd else {}
        ms_sorted = sorted(milestones.values(), key=lambda x: (ms_order.get(x["name"].lower(), 999), x["order"],
                                                               x["label"].lower()))
        return jsonify({
            "mode": t["mode"], "source": t.get("registerFile"), "sourceModified": t.get("registerModified"),
            "sourceErrors": t.get("registerErrors", []),
            "title": s["title"], "organisation": s["organisation"], "statuses": s["statuses"],
            "models": [{"name": m["name"], "label": m["label"], "order": m["order"]} for m in t["models"]],
            "milestones": ms_sorted,
            "types": [t_["name"] for t_ in s["types"]] + ["Other"],
            "docs": docs, "edits": edits, "statusEvents": status_events,
            "now": dt.datetime.now().astimezone().isoformat(timespec="seconds"),
        })

    @app.get("/api/activity")
    def activity():
        settings()
        return jsonify(store.activity(request.args.get("limit", default=300, type=int)))

    @app.get("/api/settings")
    def get_settings():
        s = settings()
        raw = store.tree()
        unmapped = {"models": set(), "milestones": set(), "variants": set()}
        for m in raw["models"]:
            if m["name"].lower() not in s["models"]:
                unmapped["models"].add(m["name"])
            for ms in m["milestones"]:
                if ms["name"].lower() not in s["milestones"]:
                    unmapped["milestones"].add(ms["name"])
                for v in ms["variants"]:
                    if v["name"].lower() not in s["variants"]:
                        unmapped["variants"].add(v["name"])
        path = settings_root / cfg.SETTINGS_NAME
        return jsonify({**{k: v for k, v in s.items() if k not in ("models", "milestones", "variants")},
                        "models": sorted(s["models"].values(), key=lambda x: x["order"]),
                        "milestones": sorted(s["milestones"].values(), key=lambda x: x["order"]),
                        "variants": sorted(s["variants"].values(), key=lambda x: x["order"]),
                        "unmapped": {k: sorted(v) for k, v in unmapped.items()},
                        "path": str(path), "exists": path.is_file(), "documentsRoot": str(store.root),
                        "errors": s["errors"] + startup_errors,
                        "mode": "register" if register()[0] is not None else "folders",
                        "register": {"path": str(register()[1]), "exists": register()[1].is_file(),
                                     "count": len((register()[0] or {}).get("docs", [])),
                                     "modified": (register()[0] or {}).get("modified"),
                                     "errors": (register()[0] or {}).get("errors", [])},
                        "canOpen": hasattr(os, "startfile")})

    @app.post("/api/settings/create")
    def make_settings():
        p = create_settings(settings_root, store.root)
        return jsonify({"path": str(p)})

    @app.post("/api/settings/open")
    def open_settings():
        p = settings_root / cfg.SETTINGS_NAME
        if not p.is_file():
            create_settings(settings_root, store.root)
        if not hasattr(os, "startfile"):
            return err(f"Open this file in Excel: {p}", 400)
        os.startfile(str(p))  # noqa: S606 - DocHub runs on the user's own PC
        return jsonify({"opened": str(p)})

    @app.get("/api/stats")
    def stats():
        t = store.tree()
        docs = list(t["rootDocuments"])
        for m in t["models"]:
            docs += m["documents"]
            for ms in m["milestones"]:
                docs += ms["documents"]
                for v in ms["variants"]:
                    docs += v["documents"]
        activity = store.activity()
        today = dt.date.today()
        days = [today - dt.timedelta(days=i) for i in range(13, -1, -1)]
        per_day = Counter()
        cells_changed = 0
        users = Counter()
        for a in activity:
            try:
                d = dt.datetime.fromisoformat(a["time"]).date()
            except (KeyError, ValueError):
                continue
            if a.get("action") in ("edit", "restore", "external"):
                cells_changed += a.get("count", 0)
            if (today - d).days < 14:
                per_day[d] += 1
            if a.get("user") and a.get("user") not in ("System", "Outside DocHub"):
                users[a["user"]] += 1
        return jsonify({
            "models": len(t["models"]),
            "milestones": sum(len(m["milestones"]) for m in t["models"]),
            "variants": sum(len(ms["variants"]) for m in t["models"] for ms in m["milestones"]),
            "documents": len(docs),
            "revisions": sum(max(0, d["revisions"] - 1) for d in docs),
            "cellsChanged": cells_changed,
            "contributors": len(users),
            "topContributors": users.most_common(5),
            "byStatus": Counter(d["status"] for d in docs),
            "daily": [{"date": d.isoformat(), "count": per_day.get(d, 0)} for d in days],
            "activity": activity[:25],
            "recentDocs": sorted(docs, key=lambda d: d["modified"], reverse=True)[:6],
            "root": t["root"],
        })

    @app.get("/api/document")
    def document():
        path = request.args["path"]
        rev = request.args.get("rev", type=int)
        doc = store.load(path, rev)
        t, _, rd = current_tree()
        if rd is not None:   # stage comes from the register; it is changed there
            def walk(n):
                for d in n.get("documents", []) + n.get("rootDocuments", []):
                    yield d
                for c in n.get("models", []) + n.get("milestones", []) + n.get("variants", []):
                    yield from walk(c)
            hit = next((d for d in walk(t) if d.get("path") == path), None)
            if hit:
                doc.update(status=hit["status"], owner=hit.get("owner", ""))
            doc["statusLocked"] = True
        return jsonify(doc)

    @app.get("/api/history")
    def history():
        revs = store.revisions(request.args["path"])
        return jsonify([{k: v for k, v in r.items() if k not in ("sha", "mtime")} for r in reversed(revs)])

    @app.post("/api/save")
    def save():
        body = request.get_json(force=True)
        try:
            result = store.save(body["path"], body.get("edits") or {}, body.get("user"),
                                body.get("note"), body.get("baseRev"), body.get("baseSha"))
        except Conflict as c:
            return err(f"{c.latest['user']} changed this document ({c.latest['time'][:16].replace('T', ' ')}) "
                       f"while you were editing. "
                       "Reload to see their changes — your edits are kept in this browser.",
                       409, latest={k: c.latest.get(k) for k in ("rev", "user", "time", "note")})
        return jsonify(result)

    @app.post("/api/restore")
    def restore():
        body = request.get_json(force=True)
        return jsonify(store.restore(body["path"], int(body["rev"]), body.get("user")))

    @app.post("/api/status")
    def status():
        body = request.get_json(force=True)
        settings()
        if register()[0] is not None:
            return err("Sign-off stages come from DocHub.xlsx — change the stage there and refresh.", 400)
        store.set_status(body["path"], body["status"], body.get("user"))
        return jsonify({"ok": True})

    def _download(data: bytes, filename: str):
        resp = send_file(io.BytesIO(data), mimetype=XLSX_MIME, as_attachment=True, download_name=filename)
        resp.headers["Content-Disposition"] = f"attachment; filename*=UTF-8''{quote(filename)}"
        return resp

    @app.get("/api/export")
    def export_get():
        path = request.args["path"]
        rev = request.args.get("rev", type=int)
        f = store.resolve(path) if rev is None else store.revision_file(path, rev)
        stem = Path(path).stem + (f"_rev{rev}" if rev is not None else "")
        return _download(f.read_bytes(), stem + Path(path).suffix)

    @app.post("/api/export")
    def export_post():
        body = request.get_json(force=True)
        path = body["path"]
        data = store.render_with_edits(path, body.get("edits") or {})
        return _download(data, Path(path).stem + Path(path).suffix)

    @app.post("/api/convert")
    def convert():
        body = request.get_json(force=True)
        return jsonify({"path": store.convert_legacy(body["path"], body.get("user"))})

    @app.post("/api/folder")
    def folder():
        body = request.get_json(force=True)
        return jsonify({"path": store.make_folder(body.get("parent", ""), body["name"], body.get("user"))})

    @app.post("/api/upload")
    def upload():
        f = request.files.get("file")
        if f is None:
            return err("No file uploaded")
        rel = store.add_document(request.form["folder"], f.filename, f.read(), request.form.get("user"))
        return jsonify({"path": rel})

    @app.post("/api/copy")
    def copy():
        body = request.get_json(force=True)
        rel = store.copy_document(body["path"], body["folder"], body.get("name"), body.get("user"))
        return jsonify({"path": rel})

    @app.post("/api/presence")
    def presence():
        body = request.get_json(force=True)
        if body.get("leave"):
            store.presence_leave(body["path"], body.get("user"), body.get("client", ""))
            return jsonify([])
        store.presence_ping(body["path"], body.get("user"), body.get("client", ""), body.get("dirty"))
        return jsonify(store.presence(body["path"], exclude_client=body.get("client")))

    @app.get("/api/whoami")
    def whoami():
        return jsonify({"user": windows_user_name()})

    @app.get("/api/ping")
    def ping():
        return jsonify({"app": "DocHub", "root": str(store.root)})

    return app


def windows_user_name() -> str:
    """Display name of the signed-in Windows / Microsoft 365 user (e.g. 'Rayan M'), else the login name."""
    try:
        import ctypes
        get = ctypes.windll.secur32.GetUserNameExW
        size = ctypes.c_ulong(0)
        get(3, None, ctypes.byref(size))           # 3 = NameDisplay
        buf = ctypes.create_unicode_buffer(size.value or 256)
        if get(3, buf, ctypes.byref(size)) and buf.value:
            return buf.value
    except Exception:
        pass
    return os.environ.get("USERNAME") or os.environ.get("USER") or ""


def default_root() -> str:
    env = os.environ.get("DOCHUB_ROOT")
    if env:
        return env
    # Installed inside the shared folder (<shared>/.dochub/app/server/app.py): serve that folder.
    here = Path(__file__).resolve().parent
    if here.parent.name == "app" and here.parent.parent.name == ".dochub":
        return str(here.parent.parent.parent)
    if os.name == "nt":
        return r"C:\Dashboard"
    return str(Path(__file__).resolve().parent.parent / "sample_data" / "Dashboard")
