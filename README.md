# PaperFlow — Local PDF ⇄ Word Converter

A self-hosted, login-free web app that converts between Word (.docx / .doc) and PDF, running entirely on your PC. No files leave your machine.

## Features

- **Word → PDF** — drives Microsoft Word's `ExportAsFixedFormat` directly with print-quality settings, font embedding (no rasterized fonts), tagged structure, and heading bookmarks. Output is identical to "File → Save as PDF" in Word with the highest-quality preset.
- **PDF → Word** — uses **Word's built-in PDF Reflow** (the engine Word uses when you `File → Open` a PDF). It performs full font matching, semantic recovery, and color/size/weight preservation — dramatically better than `pdf2docx`. Falls back to `pdf2docx` automatically if Word can't handle a particular file.
- Modern drag-and-drop UI, dark theme.
- No login. No quota. No watermarks. 500 MB upload cap.
- Files are deleted from disk immediately after you download them.

## Requirements

- **Windows 10/11**
- **Python 3.9+** (you have 3.14 — perfect)
- **Microsoft Word** (any modern version, Word 2013+) — required for the high-fidelity path in **both directions**. PDF → Word will fall back to `pdf2docx` (lower quality) if Word is missing.

## Setup & Run

The easy way — just double-click:

```
run.bat
```

…which installs dependencies and starts the server.

Or manually:

```bash
python -m pip install -r requirements.txt
python app.py
```

Then open <http://127.0.0.1:5000> in your browser.

## Project layout

```
D:\Pdf Converter\
├── app.py                  Flask web layer (routes, upload, download)
├── core/
│   ├── __init__.py
│   └── converter.py        File Processing Engine (CORE)
├── templates/index.html    UI markup
├── static/
│   ├── css/style.css
│   └── js/script.js
├── uploads/                Temp source files (auto-cleaned)
├── outputs/                Converted files (auto-deleted on download)
├── requirements.txt
└── run.bat                 Windows launcher
```

## How it works

1. The browser uploads a file to `POST /api/convert` along with the chosen `mode`.
2. `app.py` saves the upload to `uploads/`, then hands it to `ConversionEngine.convert(...)`.
3. The engine routes to the right backend:
   - **Word → PDF** — copies the file to a private temp dir, opens it in a hidden Word instance via `DispatchEx`, and exports with `ExportAsFixedFormat` (`OptimizeFor=wdExportOptimizeForPrint`, `BitmapMissingFonts=False`, `DocStructureTags=True`). COM is initialized per-thread and serialized via a global lock (Word can't be safely driven concurrently).
   - **PDF → Word** — opens the PDF in a hidden Word instance (triggering Word's PDF Reflow), then `SaveAs2` as `.docx`. If Word fails or isn't installed, falls back to `pdf2docx`.
4. The server returns a `job_id`. The browser hits `GET /download/<job_id>` to stream the file back, and the server deletes both the temp upload and the output the moment the download finishes.

## Notes & troubleshooting

- **Word → PDF fails immediately** — make sure MS Word can open by hand (no recovery dialog open). docx2pdf controls Word via COM, so any blocking dialog freezes the conversion.
- **PDF → Word produces empty pages** — your PDF may be a scanned image. `pdf2docx` does not OCR; you'd need a separate OCR pass first.
- **Port 5000 already in use** — `set PORT=5001 && python app.py`
