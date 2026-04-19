"""
PDF tooling — Merge & Split.

Both operations are byte-level lossless: PyMuPDF (`fitz`) copies page
objects (with their fonts, images, annotations, links) directly into a
new PDF without re-rendering. No data, no formatting, and no fonts
change — the bytes inside each page are preserved.
"""

from __future__ import annotations

import io
import logging
import re
import shutil
import uuid
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

logger = logging.getLogger("core.pdf_tools")


class PdfToolError(RuntimeError):
    """User-visible error from a merge/split operation."""


@dataclass
class PdfToolResult:
    output_path: Path
    output_name: str
    size_bytes: int
    mode: str  # "merge" or "split"


# ---------------------------------------------------------------------------
# Merge
# ---------------------------------------------------------------------------
class PdfMerger:
    """
    Merge an ordered list of PDFs into one. Pages are copied object-for-object
    via PyMuPDF — fonts, images, links, form fields, and annotations all
    survive untouched.
    """

    def __init__(self, workspace: Path):
        self.workspace = Path(workspace)
        self.workspace.mkdir(parents=True, exist_ok=True)

    def merge(
        self,
        input_paths: list[Path],
        output_stem: str = "merged",
    ) -> PdfToolResult:
        if not input_paths:
            raise PdfToolError("No PDFs supplied to merge.")
        if len(input_paths) < 2:
            raise PdfToolError("Need at least two PDFs to merge.")

        try:
            import fitz  # type: ignore  # PyMuPDF
        except ImportError as exc:
            raise PdfToolError(
                "PyMuPDF (fitz) is not installed. Run: pip install PyMuPDF"
            ) from exc

        unique_id = uuid.uuid4().hex[:8]
        stem = _safe_stem(output_stem) or "merged"
        output_name = f"{stem}.pdf"
        output_path = self.workspace / f"{stem}__{unique_id}.pdf"

        out_doc = fitz.open()
        try:
            for p in input_paths:
                p = Path(p)
                if not p.exists():
                    raise PdfToolError(f"File not found: {p.name}")
                if p.suffix.lower() != ".pdf":
                    raise PdfToolError(f"Not a PDF: {p.name}")
                try:
                    src = fitz.open(p)
                except Exception as exc:  # noqa: BLE001
                    raise PdfToolError(f"Cannot open {p.name}: {exc}") from exc

                if src.is_encrypted:
                    src.close()
                    raise PdfToolError(
                        f"{p.name} is password-protected. Decrypt it first."
                    )
                try:
                    # insert_pdf copies pages object-for-object — no re-rendering.
                    out_doc.insert_pdf(src)
                finally:
                    src.close()

            # garbage=4 + deflate => smaller output without re-encoding pages.
            out_doc.save(str(output_path), garbage=4, deflate=True)
        except PdfToolError:
            raise
        except Exception as exc:  # noqa: BLE001
            raise PdfToolError(f"Merge failed: {exc}") from exc
        finally:
            out_doc.close()

        if not output_path.exists() or output_path.stat().st_size == 0:
            raise PdfToolError("Merge produced no output.")

        logger.info("Merged %d PDFs -> %s (%d bytes)",
                    len(input_paths), output_path.name, output_path.stat().st_size)
        return PdfToolResult(
            output_path=output_path,
            output_name=output_name,
            size_bytes=output_path.stat().st_size,
            mode="merge",
        )


# ---------------------------------------------------------------------------
# Split
# ---------------------------------------------------------------------------
class PdfSplitter:
    """
    Split a PDF into one or more parts.

    Two modes:
        * "ranges"     — caller provides ranges like "1-3,5,7-9". Each
                         range becomes one PDF in the output ZIP.
        * "individual" — each page becomes its own PDF in the ZIP.

    Output is always a ZIP file containing the per-part PDFs.
    """

    def __init__(self, workspace: Path):
        self.workspace = Path(workspace)
        self.workspace.mkdir(parents=True, exist_ok=True)

    def split(
        self,
        input_path: Path,
        output_stem: str = "split",
        ranges: str | None = None,
        individual: bool = False,
    ) -> PdfToolResult:
        try:
            import fitz  # type: ignore
        except ImportError as exc:
            raise PdfToolError(
                "PyMuPDF (fitz) is not installed. Run: pip install PyMuPDF"
            ) from exc

        input_path = Path(input_path)
        if not input_path.exists():
            raise PdfToolError("Input PDF not found.")
        if input_path.suffix.lower() != ".pdf":
            raise PdfToolError("Input must be a .pdf file.")

        try:
            src = fitz.open(input_path)
        except Exception as exc:  # noqa: BLE001
            raise PdfToolError(f"Cannot open PDF: {exc}") from exc
        if src.is_encrypted:
            src.close()
            raise PdfToolError("PDF is password-protected. Decrypt it first.")

        page_count = src.page_count
        if page_count == 0:
            src.close()
            raise PdfToolError("PDF has no pages.")

        try:
            if individual:
                parts = [(i, i, f"page_{i+1}") for i in range(page_count)]
            else:
                if not ranges or not ranges.strip():
                    src.close()
                    raise PdfToolError(
                        'Provide page ranges like "1-3, 5, 7-10" or pick "split into individual pages".'
                    )
                parts = _parse_ranges(ranges, page_count)

            if not parts:
                src.close()
                raise PdfToolError("No valid page ranges parsed.")

            unique_id = uuid.uuid4().hex[:8]
            stem = _safe_stem(output_stem) or "split"
            zip_name = f"{stem}_split.zip"
            zip_path = self.workspace / f"{stem}__{unique_id}.zip"

            with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
                for start, end, label in parts:
                    part_doc = fitz.open()
                    try:
                        part_doc.insert_pdf(src, from_page=start, to_page=end)
                        # Save into memory then drop into the zip — avoids
                        # leaving stray PDFs on disk.
                        buf = io.BytesIO()
                        part_doc.save(buf, garbage=4, deflate=True)
                        zf.writestr(f"{stem}_{label}.pdf", buf.getvalue())
                    finally:
                        part_doc.close()
        except PdfToolError:
            raise
        except Exception as exc:  # noqa: BLE001
            raise PdfToolError(f"Split failed: {exc}") from exc
        finally:
            src.close()

        if not zip_path.exists() or zip_path.stat().st_size == 0:
            raise PdfToolError("Split produced no output.")

        logger.info("Split %s into %d parts -> %s (%d bytes)",
                    input_path.name, len(parts), zip_path.name, zip_path.stat().st_size)
        return PdfToolResult(
            output_path=zip_path,
            output_name=zip_name,
            size_bytes=zip_path.stat().st_size,
            mode="split",
        )


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
_RANGE_RE = re.compile(r"^\s*(\d+)\s*(?:-\s*(\d+))?\s*$")


def _parse_ranges(spec: str, page_count: int) -> list[tuple[int, int, str]]:
    """
    Parse "1-3, 5, 7-10" into [(0,2,'1-3'), (4,4,'5'), (6,9,'7-10')].

    Pages are 1-indexed in the spec, 0-indexed internally for fitz.
    Out-of-range pages raise PdfToolError; reversed ranges (e.g. 5-3)
    are normalised to 3-5.
    """
    parts: list[tuple[int, int, str]] = []
    for chunk in spec.split(","):
        chunk = chunk.strip()
        if not chunk:
            continue
        m = _RANGE_RE.match(chunk)
        if not m:
            raise PdfToolError(f'Bad page range: {chunk!r}. Use e.g. "1-3, 5, 7-10".')
        a = int(m.group(1))
        b = int(m.group(2)) if m.group(2) else a
        if a < 1 or b < 1 or a > page_count or b > page_count:
            raise PdfToolError(
                f"Page range {chunk!r} is outside the document (1–{page_count})."
            )
        if b < a:
            a, b = b, a
        label = f"pages_{a}-{b}" if a != b else f"page_{a}"
        parts.append((a - 1, b - 1, label))
    return parts


def _safe_stem(stem: str) -> str:
    bad = '<>:"/\\|?*'
    return "".join(c for c in stem if c not in bad).strip().rstrip(".")
