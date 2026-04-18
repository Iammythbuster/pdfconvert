"""
Flask web app for the local PDF <-> Word converter.

Run:
    python app.py

Then open http://127.0.0.1:5000 in your browser.
"""

from __future__ import annotations

import logging
import os
import sys
import threading
import uuid
from pathlib import Path

from flask import (
    Flask,
    abort,
    after_this_request,
    jsonify,
    render_template,
    request,
    send_file,
)
from werkzeug.utils import secure_filename

from core import ConversionEngine, ConversionError

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "outputs"
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)

# 500 MB cap — generous since this is single-user local.
MAX_CONTENT_LENGTH = 500 * 1024 * 1024

ALLOWED_EXTS = {".pdf", ".doc", ".docx"}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)
log = logging.getLogger("app")

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_CONTENT_LENGTH

engine = ConversionEngine(workspace=OUTPUT_DIR)

# In-memory map of job_id -> output Path. Populated after a successful
# conversion; consumed when the browser hits /download/<job_id>.
_jobs: dict[str, dict] = {}
_jobs_lock = threading.Lock()


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------
@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/convert", methods=["POST"])
def api_convert():
    mode = request.form.get("mode", "").strip()
    if mode not in {"word2pdf", "pdf2word"}:
        return jsonify(ok=False, error="Invalid conversion mode."), 400

    if "file" not in request.files:
        return jsonify(ok=False, error="No file uploaded."), 400

    f = request.files["file"]
    if not f or not f.filename:
        return jsonify(ok=False, error="No file selected."), 400

    safe_name = secure_filename(f.filename) or "upload"
    ext = Path(safe_name).suffix.lower()
    if ext not in ALLOWED_EXTS:
        return jsonify(
            ok=False,
            error=f"Unsupported file type {ext!r}. Allowed: .pdf, .doc, .docx",
        ), 400

    # Guard against mode/file mismatch up-front so we fail fast with a
    # clear message instead of deep inside the engine.
    if mode == "word2pdf" and ext == ".pdf":
        return jsonify(ok=False, error="Word→PDF mode expects a .docx or .doc file."), 400
    if mode == "pdf2word" and ext != ".pdf":
        return jsonify(ok=False, error="PDF→Word mode expects a .pdf file."), 400

    upload_id = uuid.uuid4().hex
    upload_path = UPLOAD_DIR / f"{upload_id}{ext}"
    f.save(upload_path)
    log.info("Uploaded %s (%d bytes) -> %s", safe_name, upload_path.stat().st_size, upload_path)

    try:
        result = engine.convert(upload_path, mode=mode, original_name=safe_name)
    except ConversionError as exc:
        log.exception("Conversion failed")
        engine.cleanup_file(upload_path)
        return jsonify(ok=False, error=str(exc)), 500
    except Exception as exc:  # noqa: BLE001
        log.exception("Unexpected error")
        engine.cleanup_file(upload_path)
        return jsonify(ok=False, error=f"Unexpected error: {exc}"), 500
    finally:
        # Always remove the uploaded source — we only need the output now.
        engine.cleanup_file(upload_path)

    job_id = uuid.uuid4().hex
    with _jobs_lock:
        _jobs[job_id] = {
            "path": result.output_path,
            "name": result.output_name,
        }

    return jsonify(
        ok=True,
        job_id=job_id,
        filename=result.output_name,
        size_bytes=result.size_bytes,
        mode=result.mode,
    )


@app.route("/download/<job_id>")
def download(job_id: str):
    with _jobs_lock:
        job = _jobs.get(job_id)
    if not job:
        abort(404)

    out_path: Path = job["path"]
    if not out_path.exists():
        abort(410)  # Gone

    @after_this_request
    def _cleanup(response):
        # Once the file has been streamed to the browser, drop it from
        # disk and from the jobs map. Single-user app — no need to keep.
        try:
            with _jobs_lock:
                _jobs.pop(job_id, None)
            engine.cleanup_file(out_path)
        except Exception as exc:  # noqa: BLE001
            log.warning("Post-download cleanup failed: %s", exc)
        return response

    return send_file(
        out_path,
        as_attachment=True,
        download_name=job["name"],
    )


@app.errorhandler(413)
def too_large(_e):
    return jsonify(
        ok=False,
        error=f"File too large. Limit is {MAX_CONTENT_LENGTH // (1024 * 1024)} MB.",
    ), 413


# ---------------------------------------------------------------------------
# Entrypoint
# ---------------------------------------------------------------------------
def main():
    # Clean any leftovers from a previous run.
    engine.purge_workspace(older_than_seconds=0)
    for f in UPLOAD_DIR.iterdir():
        if f.is_file():
            try:
                f.unlink()
            except OSError:
                pass

    host = os.environ.get("HOST", "127.0.0.1")
    port = int(os.environ.get("PORT", "5000"))
    debug = os.environ.get("DEBUG", "0") == "1"

    print()
    print("  ╔════════════════════════════════════════════╗")
    print("  ║   PDF ⇄ Word  Converter — running locally  ║")
    print(f"  ║   →  http://{host}:{port}                    ║")
    print("  ╚════════════════════════════════════════════╝")
    print()

    # threaded=True so the browser can poll /download while a long
    # conversion is mid-flight (and so multiple tabs don't block).
    app.run(host=host, port=port, debug=debug, threaded=True)


if __name__ == "__main__":
    main()
