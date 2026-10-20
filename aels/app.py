"""Flask web app: upload a report, label new lines, export the result.

Two modes:

* **Local** (default, ``python -m aels``): the label memory is a SQLite file
  on your own machine and the report you are working on is kept in server
  memory between clicks.
* **Hosted** (on Vercel, or with ``AELS_HOSTED=1``): the server keeps nothing
  between requests. Each visitor's label memory lives in their own browser and
  is sent along with every upload, so the same server can serve many people
  and nothing is stored online. Meant for trying the tool with the sample
  reports, not for real financial data.
"""

from __future__ import annotations

import io
import json
import os
import tempfile
import uuid
from pathlib import Path

from flask import Flask, abort, jsonify, render_template, request, send_file
from werkzeug.utils import secure_filename

from .db import LabelStore
from .processing import assign_label, export_labeled, process_sof, totals_by_section

MAX_UPLOAD_MB = 25
HOSTED_MAX_UPLOAD_MB = 4  # Vercel rejects request bodies over 4.5 MB

ROOT = Path(__file__).resolve().parent.parent
SAMPLE_DIR = ROOT / "sample_data"
SAMPLES = {"SOF_period1.xlsx", "SOF_period2.xlsx"}

EXPORT_FIELDS = {
    "commitment_item", "description", "obligation_doc", "posting_date",
    "reference", "mission", "amount", "section", "status_text", "label_source",
}


def is_hosted() -> bool:
    return bool(os.environ.get("AELS_HOSTED") or os.environ.get("VERCEL"))


def _summary(items: list[dict]) -> dict:
    return {
        "labeled": sum(1 for i in items if i["section"]),
        "unlabeled": sum(1 for i in items if not i["section"]),
        "totals": totals_by_section(items),
    }


def create_app(db_path: str | None = None, data_dir: str | None = None,
               hosted: bool | None = None) -> Flask:
    app = Flask(__name__)
    hosted = is_hosted() if hosted is None else hosted
    app.config["MAX_CONTENT_LENGTH"] = (HOSTED_MAX_UPLOAD_MB if hosted else MAX_UPLOAD_MB) * 1024 * 1024

    @app.get("/")
    def index():
        return render_template("index.html", hosted=hosted)

    @app.get("/samples/<name>")
    def sample(name: str):
        if name not in SAMPLES:
            abort(404)
        return send_file(SAMPLE_DIR / name, as_attachment=True, download_name=name)

    @app.errorhandler(413)
    def too_large(_):
        limit = HOSTED_MAX_UPLOAD_MB if hosted else MAX_UPLOAD_MB
        return jsonify(error=f"That file is larger than {limit} MB."), 413

    if hosted:
        _add_hosted_routes(app)
    else:
        _add_local_routes(app, db_path, data_dir)
    return app


# --------------------------------------------------------------------------
# Local mode: SQLite file on disk, reports kept in server memory
# --------------------------------------------------------------------------

def _add_local_routes(app: Flask, db_path: str | None, data_dir: str | None) -> None:
    data_dir = Path(data_dir or os.environ.get("AELS_DATA_DIR", "data"))
    upload_dir = data_dir / "uploads"
    output_dir = data_dir / "outputs"
    upload_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    store = LabelStore(db_path or os.environ.get("AELS_DB_PATH", str(data_dir / "aels.db")))

    # Parsed reports kept in memory while you work on them, keyed by session id.
    # Labels are written to the database immediately, so nothing learned is
    # lost if the server restarts -- only the in-progress view is.
    sessions: dict[str, dict] = {}

    def _session_or_404(session_id: str | None):
        sess = sessions.get(session_id or "")
        if sess is None:
            return None, (jsonify(error="Session not found. Please upload the file again."), 404)
        return sess, None

    @app.post("/api/upload")
    def upload():
        file = request.files.get("file")
        if file is None or not file.filename:
            return jsonify(error="No file was uploaded."), 400
        if not file.filename.lower().endswith(".xlsx"):
            return jsonify(error="Please upload an .xlsx file."), 400

        session_id = uuid.uuid4().hex[:12]
        filename = secure_filename(file.filename)
        path = upload_dir / f"{session_id}_{filename}"
        file.save(path)

        try:
            result = process_sof(str(path), store)
        except Exception as exc:  # surface parsing problems to the user
            path.unlink(missing_ok=True)
            return jsonify(error=f"Could not read this file: {exc}"), 422

        sessions[session_id] = {"filename": filename, "items": result["items"]}
        return jsonify(
            session_id=session_id,
            filename=filename,
            items=result["items"],
            stats=result["stats"],
            sections=store.get_sections(),
            summary=_summary(result["items"]),
        )

    @app.post("/api/label")
    def label():
        data = request.get_json(silent=True) or {}
        sess, error = _session_or_404(data.get("session_id"))
        if error:
            return error

        commitment_item = (data.get("commitment_item") or "").strip()
        description = (data.get("description") or "").strip()
        section = (data.get("section") or "").strip()
        if not (commitment_item and section):
            return jsonify(error="commitment_item and section are required."), 400

        store.save_label(commitment_item, description, section)
        updated = assign_label(sess["items"], commitment_item, description, section)
        return jsonify(ok=True, updated=updated, summary=_summary(sess["items"]))

    @app.get("/api/sections")
    def get_sections():
        return jsonify(sections=store.get_sections())

    @app.post("/api/sections")
    def add_section():
        name = ((request.get_json(silent=True) or {}).get("name") or "").strip()
        if not name:
            return jsonify(error="Section name is required."), 400
        store.add_section(name)
        return jsonify(sections=store.get_sections())

    @app.post("/api/export")
    def export():
        data = request.get_json(silent=True) or {}
        sess, error = _session_or_404(data.get("session_id"))
        if error:
            return error

        out_name = sess["filename"].rsplit(".", 1)[0] + "_LABELED.xlsx"
        out_path = output_dir / f"{data['session_id']}_{out_name}"
        export_labeled(sess["items"], str(out_path))
        return send_file(out_path, as_attachment=True, download_name=out_name)


# --------------------------------------------------------------------------
# Hosted mode: nothing kept on the server between requests
# --------------------------------------------------------------------------

def _add_hosted_routes(app: Flask) -> None:

    @app.post("/api/upload")
    def upload():
        file = request.files.get("file")
        if file is None or not file.filename:
            return jsonify(error="No file was uploaded."), 400
        if not file.filename.lower().endswith(".xlsx"):
            return jsonify(error="Please upload an .xlsx file."), 400
        try:
            memory = json.loads(request.form.get("memory") or "{}")
        except ValueError:
            memory = {}
        if not isinstance(memory, dict):
            memory = {}

        filename = secure_filename(file.filename) or "report.xlsx"
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / filename
            file.save(path)
            store = LabelStore(str(Path(tmp) / "memory.db"))
            store.load(memory)
            try:
                result = process_sof(str(path), store)
            except Exception as exc:  # surface parsing problems to the user
                return jsonify(error=f"Could not read this file: {exc}"), 422
            snapshot = store.dump()

        return jsonify(
            filename=filename,
            items=result["items"],
            stats=result["stats"],
            sections=snapshot["sections"],
            memory=snapshot,
            summary=_summary(result["items"]),
        )

    @app.post("/api/export")
    def export():
        data = request.get_json(silent=True) or {}
        items = data.get("items")
        if not isinstance(items, list) or not all(isinstance(i, dict) for i in items):
            return jsonify(error="Nothing to export. Please upload the file again."), 400
        clean = []
        for i in items:
            row = {k: i.get(k, "") for k in EXPORT_FIELDS}
            try:
                row["amount"] = float(row["amount"] or 0)
            except (TypeError, ValueError):
                row["amount"] = 0.0
            for k in EXPORT_FIELDS - {"amount"}:
                row[k] = "" if row[k] is None else str(row[k])
            clean.append(row)

        base = secure_filename(str(data.get("filename") or "report.xlsx")).rsplit(".", 1)[0] or "report"
        out_name = base + "_LABELED.xlsx"
        buf = io.BytesIO()
        export_labeled(clean, buf)
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name=out_name,
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def main() -> None:
    port = int(os.environ.get("PORT", 5050))
    print(f"Automated Expenditure Labeling System running at http://localhost:{port}")
    create_app(hosted=False).run(host="127.0.0.1", port=port, debug=False)


if __name__ == "__main__":
    main()
