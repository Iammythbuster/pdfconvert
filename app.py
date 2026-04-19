"""
Flask web app for the local PaperFlow converter.

Tools exposed:
    - Word -> PDF, PDF -> Word, Excel -> PDF, PowerPoint -> PDF
    - Merge PDFs
    - Split PDF (by page ranges or into individual pages)

Run:
    python app.py
Then open http://127.0.0.1:5000
"""

from __future__ import annotations

import logging
import os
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

from core import (
    ConversionEngine,
    ConversionError,
    PdfMerger,
    PdfSplitter,
    PdfToolError,
)

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "outputs"
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)

# 500 MB cap per request — generous for single-user local.
MAX_CONTENT_LENGTH = 500 * 1024 * 1024

# Per-mode allowed extensions for the single-file /api/convert endpoint.
CONVERT_MODES = {
    "word2pdf":  {".docx", ".doc"},
    "pdf2word":  {".pdf"},
    "excel2pdf": {".xlsx", ".xls", ".xlsm", ".xlsb", ".csv"},
    "ppt2pdf":   {".pptx", ".ppt", ".pptm"},
}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)
log = logging.getLogger("app")

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_CONTENT_LENGTH

engine   = ConversionEngine(workspace=OUTPUT_DIR)
merger   = PdfMerger(workspace=OUTPUT_DIR)
splitter = PdfSplitter(workspace=OUTPUT_DIR)

# job_id -> {"path": Path, "name": str}
_jobs: dict[str, dict] = {}
_jobs_lock = threading.Lock()


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def _save_upload(file_storage, prefix: str = "") -> tuple[Path, str, str]:
    """Persist an upload to UPLOAD_DIR. Returns (path, safe_name, ext)."""
    safe_name = secure_filename(file_storage.filename or "") or "upload"
    ext = Path(safe_name).suffix.lower()
    upload_path = UPLOAD_DIR / f"{prefix}{uuid.uuid4().hex}{ext}"
    file_storage.save(upload_path)
    return upload_path, safe_name, ext


def _register_job(path: Path, name: str) -> str:
    job_id = uuid.uuid4().hex
    with _jobs_lock:
        _jobs[job_id] = {"path": path, "name": name}
    return job_id


def _cleanup(*paths: Path) -> None:
    for p in paths:
        try:
            Path(p).unlink(missing_ok=True)
        except Exception as exc:  # noqa: BLE001
            log.warning("Cleanup failed for %s: %s", p, exc)


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------
@app.route("/")
def index():
    return render_template("index.html")


# --- Single-file conversion (Word/Excel/PPT <-> PDF) -----------------------
@app.route("/api/convert", methods=["POST"])
def api_convert():
    mode = request.form.get("mode", "").strip()
    if mode not in CONVERT_MODES:
        return jsonify(ok=False, error="Invalid conversion mode."), 400

    if "file" not in request.files:
        return jsonify(ok=False, error="No file uploaded."), 400

    f = request.files["file"]
    if not f or not f.filename:
        return jsonify(ok=False, error="No file selected."), 400

    upload_path, safe_name, ext = _save_upload(f)
    if ext not in CONVERT_MODES[mode]:
        _cleanup(upload_path)
        allowed = ", ".join(sorted(CONVERT_MODES[mode]))
        return jsonify(
            ok=False,
            error=f"Wrong file type for this tool. Allowed: {allowed}",
        ), 400

    log.info("Convert (%s) %s (%d bytes)", mode, safe_name, upload_path.stat().st_size)

    try:
        result = engine.convert(upload_path, mode=mode, original_name=safe_name)
    except ConversionError as exc:
        log.exception("Conversion failed")
        return jsonify(ok=False, error=str(exc)), 500
    except Exception as exc:  # noqa: BLE001
        log.exception("Unexpected error")
        return jsonify(ok=False, error=f"Unexpected error: {exc}"), 500
    finally:
        _cleanup(upload_path)

    job_id = _register_job(result.output_path, result.output_name)
    return jsonify(
        ok=True,
        job_id=job_id,
        filename=result.output_name,
        size_bytes=result.size_bytes,
        mode=result.mode,
    )


# --- Merge multiple PDFs ---------------------------------------------------
@app.route("/api/merge", methods=["POST"])
def api_merge():
    files = request.files.getlist("files")
    if not files:
        return jsonify(ok=False, error="No PDFs uploaded."), 400
    if len(files) < 2:
        return jsonify(ok=False, error="Pick at least two PDFs to merge."), 400

    # The browser sends files in the user-chosen order via FormData.append();
    # request.files.getlist preserves that order.
    saved: list[Path] = []
    try:
        for f in files:
            if not f or not f.filename:
                continue
            up, _name, ext = _save_upload(f, prefix="m_")
            if ext != ".pdf":
                _cleanup(*saved, up)
                return jsonify(
                    ok=False,
                    error=f"All files must be PDFs. Got {f.filename!r}.",
                ), 400
            saved.append(up)

        if len(saved) < 2:
            _cleanup(*saved)
            return jsonify(ok=False, error="Pick at least two PDFs to merge."), 400

        try:
            result = merger.merge(saved, output_stem="merged")
        except PdfToolError as exc:
            log.exception("Merge failed")
            return jsonify(ok=False, error=str(exc)), 500
    finally:
        _cleanup(*saved)

    job_id = _register_job(result.output_path, result.output_name)
    return jsonify(
        ok=True,
        job_id=job_id,
        filename=result.output_name,
        size_bytes=result.size_bytes,
        mode=result.mode,
        parts=len(files),
    )


# --- Split a single PDF into ranges or per-page ----------------------------
@app.route("/api/split", methods=["POST"])
def api_split():
    if "file" not in request.files:
        return jsonify(ok=False, error="No PDF uploaded."), 400

    f = request.files["file"]
    if not f or not f.filename:
        return jsonify(ok=False, error="No file selected."), 400

    individual = request.form.get("individual", "false").lower() in ("1", "true", "yes")
    ranges = request.form.get("ranges", "").strip()

    if not individual and not ranges:
        return jsonify(
            ok=False,
            error='Provide page ranges like "1-3, 5, 7-10" or enable "individual pages".',
        ), 400

    upload_path, safe_name, ext = _save_upload(f, prefix="s_")
    if ext != ".pdf":
        _cleanup(upload_path)
        return jsonify(ok=False, error="Split requires a .pdf file."), 400

    log.info("Split %s (%d bytes) individual=%s ranges=%r",
             safe_name, upload_path.stat().st_size, individual, ranges)

    stem = Path(safe_name).stem or "split"
    try:
        result = splitter.split(
            upload_path,
            output_stem=stem,
            ranges=ranges or None,
            individual=individual,
        )
    except PdfToolError as exc:
        log.exception("Split failed")
        return jsonify(ok=False, error=str(exc)), 500
    finally:
        _cleanup(upload_path)

    job_id = _register_job(result.output_path, result.output_name)
    return jsonify(
        ok=True,
        job_id=job_id,
        filename=result.output_name,
        size_bytes=result.size_bytes,
        mode=result.mode,
    )


# --- Download (one-shot, auto-deletes after streaming) ---------------------
@app.route("/download/<job_id>")
def download(job_id: str):
    with _jobs_lock:
        job = _jobs.get(job_id)
    if not job:
        abort(404)

    out_path: Path = job["path"]
    if not out_path.exists():
        abort(410)

    @after_this_request
    def _post(response):
        try:
            with _jobs_lock:
                _jobs.pop(job_id, None)
            _cleanup(out_path)
        except Exception as exc:  # noqa: BLE001
            log.warning("Post-download cleanup failed: %s", exc)
        return response

    return send_file(out_path, as_attachment=True, download_name=job["name"])


@app.errorhandler(413)
def too_large(_e):
    return jsonify(
        ok=False,
        error=f"File too large. Limit is {MAX_CONTENT_LENGTH // (1024 * 1024)} MB per request.",
    ), 413


# ---------------------------------------------------------------------------
# Entrypoint
# ---------------------------------------------------------------------------
def main():
    # Wipe any leftovers from a previous run.
    for d in (UPLOAD_DIR, OUTPUT_DIR):
        for f in d.iterdir():
            if f.is_file():
                try:
                    f.unlink()
                except OSError:
                    pass

    host  = os.environ.get("HOST", "127.0.0.1")
    port  = int(os.environ.get("PORT", "5000"))
    debug = os.environ.get("DEBUG", "0") == "1"

    print()
    print("  ╔════════════════════════════════════════════╗")
    print("  ║   PaperFlow — running locally              ║")
    print(f"  ║   →  http://{host}:{port}                    ║")
    print("  ╚════════════════════════════════════════════╝")
    print()

    app.run(host=host, port=port, debug=debug, threaded=True)


if __name__ == "__main__":
    main()
