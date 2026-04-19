# PaperFlow — Local PDF & Office Toolbox

A self-hosted, login-free web app for PDF and Office conversions — **runs entirely on your PC, no files ever leave the machine**.

## Tools

| Tool | Engine | Fidelity |
|---|---|---|
| **Word → PDF** | Word COM `ExportAsFixedFormat` (print quality, embedded fonts, tagged structure) | Identical to "Save as PDF" in Word |
| **PDF → Word** | Word's built-in **PDF Reflow** (`Documents.Open` + `SaveAs2`) — with `pdf2docx` fallback | Fonts, sizes, colors, tables, images preserved |
| **Excel → PDF** | Excel COM `ExportAsFixedFormat` (standard quality, vector text) | All sheets, print areas, formatting preserved |
| **PowerPoint → PDF** | PowerPoint COM `SaveAs(ppSaveAsPDF)` | Slide layouts, master fonts, media preserved |
| **Merge PDFs** | PyMuPDF `insert_pdf` (copies page objects byte-for-byte) | **Byte-level lossless** — no re-rendering |
| **Split PDF** | PyMuPDF page extraction into a ZIP | **Byte-level lossless** — accepts ranges like `1-3, 5, 7-10` or "every page" |

- Modern drag-and-drop UI, dark theme.
- No login. No quota. No watermarks. 500 MB per request.
- Files are deleted from disk immediately after you download them.
- Merge list supports drag-to-reorder so pages come out in the order you want.

## Requirements

- **Windows 10/11**
- **Python 3.9+**
- **Microsoft Office** (Word / Excel / PowerPoint) — required for the relevant conversion tools. Merge and Split don't need Office at all.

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

Then open <http://127.0.0.1:5000>.

## Project layout

```
D:\Pdf Converter\
├── app.py                  Flask routes (convert / merge / split / download)
├── core/
│   ├── __init__.py
│   ├── converter.py        Office → PDF / PDF → Word (COM-driven)
│   └── pdf_tools.py        PDF Merger + Splitter (PyMuPDF, lossless)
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

- **Office → PDF / PDF → Word** — the file is copied to a private temp dir and opened in a hidden Office instance spawned via `DispatchEx` (won't hijack any Office window you have open). Each conversion uses the highest-fidelity export option Office exposes. COM is initialized per-thread and serialized via a global lock (Office apps can't be driven concurrently).
- **Merge** — `fitz.Document.insert_pdf` copies pages object-for-object — including fonts, images, annotations, and form fields — no re-rendering, no re-encoding.
- **Split** — `fitz.Document.insert_pdf(src, from_page, to_page)` extracts the requested ranges into fresh PDFs, zipped up and streamed back.
- **Download cleanup** — `GET /download/<job_id>` streams the file and deletes it immediately after the response is sent (one-shot download).

## Notes & troubleshooting

- **Office tool fails immediately** — make sure the relevant Office app can open by hand (no recovery dialog). All COM calls block on any open Office dialog.
- **PDF → Word produces empty pages** — your PDF may be a scanned image. Word's Reflow doesn't OCR; use a separate OCR pass first (e.g. Adobe Acrobat's "Recognize Text").
- **Port 5000 already in use** — `set PORT=5001 && python app.py`
- **Merge / Split don't need Office** — if you only use these two, you can skip the Office requirement entirely.
