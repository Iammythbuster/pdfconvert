"""
File Processing Engine (CORE) — high-fidelity edition
======================================================

Drives Microsoft Word directly via COM for both directions:

    * Word -> PDF   uses Word.ExportAsFixedFormat with print-quality
                    settings, font embedding, and structure tags.
                    Output is byte-for-byte equivalent to "File > Save
                    as PDF" inside Word with the highest-quality preset.

    * PDF  -> Word  uses Word's built-in PDF Reflow engine (the same
                    code path Word uses when you File > Open a PDF).
                    This dramatically out-performs pdf2docx for fonts,
                    colors, sizes, tables, and layout because Word
                    performs full font matching and semantic recovery.

Fallback: if Word is unavailable or PDF Reflow fails on a particular
file, PDF -> Word falls back to pdf2docx so the app still works.

Threading: Word's COM server is single-apartment-threaded; every call
is serialised behind a global lock and uses DispatchEx so each request
gets its own Word process (clean isolation, no shared document state).
"""

from __future__ import annotations

import logging
import os
import shutil
import sys
import tempfile
import threading
import time
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import Literal, Optional

logger = logging.getLogger("core.converter")

# Word COM is not safe to drive concurrently. One global lock keeps
# things sane for a single-user local app.
_WORD_LOCK = threading.Lock()


# ---------------------------------------------------------------------------
# Word constants we care about (avoids needing the makepy-generated module).
# Source: Microsoft Office VBA reference.
# ---------------------------------------------------------------------------
class WdConst:
    # SaveAs / FileFormat
    wdFormatDocumentDefault = 16   # .docx (Word 2007+ XML)
    wdFormatPDF             = 17

    # ExportAsFixedFormat
    wdExportFormatPDF              = 17
    wdExportOptimizeForPrint       = 0    # highest-quality, print-ready
    wdExportOptimizeForOnscreen    = 1
    wdExportAllDocument            = 0
    wdExportDocumentContent        = 0
    wdExportCreateHeadingBookmarks = 1

    # DisplayAlerts
    wdAlertsNone = 0

    # Document.Close SaveChanges
    wdDoNotSaveChanges = 0


class XlConst:
    """Excel automation constants."""
    xlTypePDF          = 0   # XlFixedFormatType
    xlQualityStandard  = 0   # XlFixedFormatQuality (high quality, vector)
    xlQualityMinimum   = 1


class PpConst:
    """PowerPoint automation constants."""
    ppSaveAsPDF             = 32  # PpSaveAsFileType
    ppFixedFormatTypePDF    = 2
    ppFixedFormatIntentPrint = 2  # high quality, print-ready


class ConversionError(RuntimeError):
    """Raised for any user-visible conversion failure."""


@dataclass
class ConversionResult:
    output_path: Path
    output_name: str
    size_bytes: int
    mode: str  # "word2pdf" or "pdf2word"


# ---------------------------------------------------------------------------
# Engine
# ---------------------------------------------------------------------------
class ConversionEngine:
    SUPPORTED_WORD_EXTS  = {".docx", ".doc"}
    SUPPORTED_PDF_EXTS   = {".pdf"}
    SUPPORTED_EXCEL_EXTS = {".xlsx", ".xls", ".xlsm", ".xlsb", ".csv"}
    SUPPORTED_PPT_EXTS   = {".pptx", ".ppt", ".pptm"}

    def __init__(self, workspace: Path):
        self.workspace = Path(workspace)
        self.workspace.mkdir(parents=True, exist_ok=True)

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------
    def convert(
        self,
        input_path: Path,
        mode: Literal["word2pdf", "pdf2word", "excel2pdf", "ppt2pdf"],
        original_name: Optional[str] = None,
    ) -> ConversionResult:
        input_path = Path(input_path)
        if not input_path.exists():
            raise ConversionError(f"Input file not found: {input_path}")

        stem = Path(original_name).stem if original_name else input_path.stem
        stem = self._safe_stem(stem) or "converted"

        if mode == "word2pdf":
            self._validate_ext(input_path, self.SUPPORTED_WORD_EXTS, "Word")
            return self._word_to_pdf(input_path, stem)
        if mode == "pdf2word":
            self._validate_ext(input_path, self.SUPPORTED_PDF_EXTS, "PDF")
            return self._pdf_to_word(input_path, stem)
        if mode == "excel2pdf":
            self._validate_ext(input_path, self.SUPPORTED_EXCEL_EXTS, "Excel")
            return self._excel_to_pdf(input_path, stem)
        if mode == "ppt2pdf":
            self._validate_ext(input_path, self.SUPPORTED_PPT_EXTS, "PowerPoint")
            return self._powerpoint_to_pdf(input_path, stem)
        raise ConversionError(f"Unknown conversion mode: {mode!r}")

    # ------------------------------------------------------------------
    # Word -> PDF  (Word.ExportAsFixedFormat)
    # ------------------------------------------------------------------
    def _word_to_pdf(self, input_path: Path, stem: str) -> ConversionResult:
        """
        Use Word's ExportAsFixedFormat with the highest-fidelity options:

            * OptimizeFor = wdExportOptimizeForPrint  (max quality, no
              downsampling of images)
            * BitmapMissingFonts = False              (embed real font
              outlines; never rasterize text)
            * IncludeDocProps + DocStructureTags      (preserve metadata,
              tagged structure for accessibility/search)
            * CreateBookmarks from headings           (navigable PDF)
        """
        unique_id = uuid.uuid4().hex[:8]
        output_name = f"{stem}.pdf"
        output_path = self.workspace / f"{stem}__{unique_id}.pdf"

        # Work in a private temp dir to dodge long-path / odd-character
        # issues that occasionally trip Word.
        with tempfile.TemporaryDirectory(prefix="w2p_") as tmpdir:
            tmp_in = Path(tmpdir) / f"input{input_path.suffix.lower()}"
            tmp_out = Path(tmpdir) / "output.pdf"
            shutil.copy2(input_path, tmp_in)

            with _WORD_LOCK:
                self._init_com()
                word = None
                doc = None
                try:
                    word = self._spawn_word()
                    doc = word.Documents.Open(
                        FileName=str(tmp_in.resolve()),
                        ReadOnly=True,
                        AddToRecentFiles=False,
                        ConfirmConversions=False,
                        Visible=False,
                    )
                    doc.ExportAsFixedFormat(
                        OutputFileName=str(tmp_out.resolve()),
                        ExportFormat=WdConst.wdExportFormatPDF,
                        OpenAfterExport=False,
                        OptimizeFor=WdConst.wdExportOptimizeForPrint,
                        Range=WdConst.wdExportAllDocument,
                        Item=WdConst.wdExportDocumentContent,
                        IncludeDocProps=True,
                        KeepIRM=True,
                        CreateBookmarks=WdConst.wdExportCreateHeadingBookmarks,
                        DocStructureTags=True,
                        BitmapMissingFonts=False,
                        UseISO19005_1=False,  # standard PDF, not PDF/A
                    )
                except Exception as exc:  # noqa: BLE001
                    raise ConversionError(
                        f"Word→PDF failed: {exc}. "
                        "Make sure Microsoft Word is installed and not "
                        "blocked by an open dialog."
                    ) from exc
                finally:
                    self._safe_close(doc)
                    self._safe_quit(word)
                    self._uninit_com()

            if not tmp_out.exists() or tmp_out.stat().st_size == 0:
                raise ConversionError(
                    "Word produced no output. The source file may be "
                    "corrupt or password-protected."
                )

            shutil.move(str(tmp_out), output_path)

        logger.info("Word→PDF OK: %s (%d bytes)", output_path.name, output_path.stat().st_size)
        return ConversionResult(
            output_path=output_path,
            output_name=output_name,
            size_bytes=output_path.stat().st_size,
            mode="word2pdf",
        )

    # ------------------------------------------------------------------
    # PDF -> Word  (Word's PDF Reflow, with pdf2docx fallback)
    # ------------------------------------------------------------------
    def _pdf_to_word(self, input_path: Path, stem: str) -> ConversionResult:
        """
        Word's PDF Reflow (introduced in Word 2013) is the highest-quality
        PDF -> DOCX converter generally available. It performs:

            * full font substitution / matching against installed fonts
            * paragraph + heading reconstruction
            * table recovery (real Word tables, not text-boxes)
            * accurate color, size, weight, and style preservation
            * image extraction at original resolution

        We try it first. Only if Word is missing or chokes on the file
        do we fall back to pdf2docx.
        """
        unique_id = uuid.uuid4().hex[:8]
        output_name = f"{stem}.docx"
        output_path = self.workspace / f"{stem}__{unique_id}.docx"

        # --- Primary: Word PDF Reflow ---
        try:
            self._pdf_to_word_via_word(input_path, output_path)
            logger.info("PDF→Word OK (Word reflow): %s (%d bytes)",
                        output_path.name, output_path.stat().st_size)
            return ConversionResult(
                output_path=output_path,
                output_name=output_name,
                size_bytes=output_path.stat().st_size,
                mode="pdf2word",
            )
        except ConversionError as exc:
            logger.warning("Word reflow unavailable/failed (%s) — falling back to pdf2docx", exc)

        # --- Fallback: pdf2docx ---
        try:
            from pdf2docx import Converter as PdfConverter
        except ImportError as exc:
            raise ConversionError(
                "Both Word and pdf2docx are unavailable. "
                "Install Microsoft Word for best quality, or run: pip install pdf2docx"
            ) from exc

        cv = PdfConverter(str(input_path))
        try:
            cv.convert(str(output_path), start=0, end=None)
        except Exception as exc:  # noqa: BLE001
            raise ConversionError(
                f"PDF→Word fallback failed: {exc}. The PDF may be encrypted, "
                "scanned (image-only), or malformed."
            ) from exc
        finally:
            cv.close()

        if not output_path.exists() or output_path.stat().st_size == 0:
            raise ConversionError("PDF→Word produced no output.")

        logger.info("PDF→Word OK (pdf2docx fallback): %s (%d bytes)",
                    output_path.name, output_path.stat().st_size)
        return ConversionResult(
            output_path=output_path,
            output_name=output_name,
            size_bytes=output_path.stat().st_size,
            mode="pdf2word",
        )

    def _pdf_to_word_via_word(self, input_path: Path, output_path: Path) -> None:
        """
        Drive Word's PDF Reflow. Raises ConversionError if Word is
        unavailable, the conversion dialog can't be suppressed, or the
        save fails.
        """
        with tempfile.TemporaryDirectory(prefix="p2w_") as tmpdir:
            tmp_in = Path(tmpdir) / "input.pdf"
            tmp_out = Path(tmpdir) / "output.docx"
            shutil.copy2(input_path, tmp_in)

            with _WORD_LOCK:
                self._init_com()
                word = None
                doc = None
                try:
                    word = self._spawn_word()

                    # Pre-emptively suppress the "Word will now convert
                    # your PDF…" prompt by writing the registry hint for
                    # this session. If it fails (perm denied), Word will
                    # still proceed because DisplayAlerts = wdAlertsNone.
                    self._suppress_pdf_prompt(word)

                    # Open the PDF — this triggers PDF Reflow.
                    doc = word.Documents.Open(
                        FileName=str(tmp_in.resolve()),
                        ConfirmConversions=False,
                        ReadOnly=False,
                        AddToRecentFiles=False,
                        Visible=False,
                    )

                    # Save as .docx with default Word format.
                    doc.SaveAs2(
                        FileName=str(tmp_out.resolve()),
                        FileFormat=WdConst.wdFormatDocumentDefault,
                        AddToRecentFiles=False,
                    )
                except Exception as exc:  # noqa: BLE001
                    raise ConversionError(
                        f"Word PDF Reflow failed: {exc}"
                    ) from exc
                finally:
                    self._safe_close(doc)
                    self._safe_quit(word)
                    self._uninit_com()

            if not tmp_out.exists() or tmp_out.stat().st_size == 0:
                raise ConversionError("Word produced no .docx output.")

            shutil.move(str(tmp_out), output_path)

    # ------------------------------------------------------------------
    # Excel -> PDF  (Excel.Workbook.ExportAsFixedFormat)
    # ------------------------------------------------------------------
    def _excel_to_pdf(self, input_path: Path, stem: str) -> ConversionResult:
        """
        Use Excel's ExportAsFixedFormat with standard quality (vector
        text, embedded fonts). Exports the entire workbook (all visible
        sheets) to a single PDF, preserving print areas, page breaks,
        and cell formatting.
        """
        unique_id = uuid.uuid4().hex[:8]
        output_name = f"{stem}.pdf"
        output_path = self.workspace / f"{stem}__{unique_id}.pdf"

        with tempfile.TemporaryDirectory(prefix="x2p_") as tmpdir:
            tmp_in = Path(tmpdir) / f"input{input_path.suffix.lower()}"
            tmp_out = Path(tmpdir) / "output.pdf"
            shutil.copy2(input_path, tmp_in)

            with _WORD_LOCK:  # reuse the Office-COM serialization lock
                self._init_com()
                excel = None
                wb = None
                try:
                    excel = self._spawn_excel()
                    wb = excel.Workbooks.Open(
                        Filename=str(tmp_in.resolve()),
                        ReadOnly=True,
                        UpdateLinks=0,
                        AddToMru=False,
                    )
                    wb.ExportAsFixedFormat(
                        Type=XlConst.xlTypePDF,
                        Filename=str(tmp_out.resolve()),
                        Quality=XlConst.xlQualityStandard,
                        IncludeDocProperties=True,
                        IgnorePrintAreas=False,
                        OpenAfterPublish=False,
                    )
                except Exception as exc:  # noqa: BLE001
                    raise ConversionError(
                        f"Excel→PDF failed: {exc}. Make sure Microsoft "
                        "Excel is installed and the workbook isn't password-protected."
                    ) from exc
                finally:
                    self._safe_close_workbook(wb)
                    self._safe_quit(excel)
                    self._uninit_com()

            if not tmp_out.exists() or tmp_out.stat().st_size == 0:
                raise ConversionError("Excel produced no PDF output.")

            shutil.move(str(tmp_out), output_path)

        logger.info("Excel→PDF OK: %s (%d bytes)", output_path.name, output_path.stat().st_size)
        return ConversionResult(
            output_path=output_path,
            output_name=output_name,
            size_bytes=output_path.stat().st_size,
            mode="excel2pdf",
        )

    # ------------------------------------------------------------------
    # PowerPoint -> PDF  (Presentation.SaveAs ppSaveAsPDF)
    # ------------------------------------------------------------------
    def _powerpoint_to_pdf(self, input_path: Path, stem: str) -> ConversionResult:
        """
        Use PowerPoint's native SaveAs to PDF. PowerPoint's PDF export
        preserves slide layouts, master fonts, animations-as-static-frames,
        and embedded media exactly as they appear on the slide.

        Note: PowerPoint cannot be made fully invisible (Visible=False is
        not honored on every version), but WithWindow=False on Open
        prevents a window from appearing.
        """
        unique_id = uuid.uuid4().hex[:8]
        output_name = f"{stem}.pdf"
        output_path = self.workspace / f"{stem}__{unique_id}.pdf"

        with tempfile.TemporaryDirectory(prefix="p2p_") as tmpdir:
            tmp_in = Path(tmpdir) / f"input{input_path.suffix.lower()}"
            tmp_out = Path(tmpdir) / "output.pdf"
            shutil.copy2(input_path, tmp_in)

            with _WORD_LOCK:
                self._init_com()
                ppt = None
                pres = None
                try:
                    ppt = self._spawn_powerpoint()
                    pres = ppt.Presentations.Open(
                        FileName=str(tmp_in.resolve()),
                        ReadOnly=True,
                        Untitled=False,
                        WithWindow=False,
                    )
                    pres.SaveAs(
                        str(tmp_out.resolve()),
                        PpConst.ppSaveAsPDF,
                    )
                except Exception as exc:  # noqa: BLE001
                    raise ConversionError(
                        f"PowerPoint→PDF failed: {exc}. Make sure Microsoft "
                        "PowerPoint is installed and the file isn't password-protected."
                    ) from exc
                finally:
                    self._safe_close_presentation(pres)
                    self._safe_quit(ppt)
                    self._uninit_com()

            if not tmp_out.exists() or tmp_out.stat().st_size == 0:
                raise ConversionError("PowerPoint produced no PDF output.")

            shutil.move(str(tmp_out), output_path)

        logger.info("PPT→PDF OK: %s (%d bytes)", output_path.name, output_path.stat().st_size)
        return ConversionResult(
            output_path=output_path,
            output_name=output_name,
            size_bytes=output_path.stat().st_size,
            mode="ppt2pdf",
        )

    # ------------------------------------------------------------------
    # COM / Word helpers
    # ------------------------------------------------------------------
    @staticmethod
    def _spawn_word():
        """
        Launch a fresh, hidden Word process. DispatchEx avoids hijacking
        an already-running Word instance the user might have open.
        """
        try:
            import win32com.client  # type: ignore
        except ImportError as exc:
            raise ConversionError(
                "pywin32 is not installed. Run: pip install pywin32"
            ) from exc

        try:
            word = win32com.client.DispatchEx("Word.Application")
        except Exception as exc:  # noqa: BLE001
            raise ConversionError(
                "Microsoft Word is not installed or is not COM-accessible."
            ) from exc

        # Belt-and-braces: invisible, no prompts.
        try:
            word.Visible = False
            word.DisplayAlerts = WdConst.wdAlertsNone
            word.ScreenUpdating = False
        except Exception:  # noqa: BLE001
            pass
        return word

    @staticmethod
    def _spawn_excel():
        """Launch a fresh hidden Excel process via DispatchEx."""
        try:
            import win32com.client  # type: ignore
        except ImportError as exc:
            raise ConversionError("pywin32 is not installed.") from exc
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
        except Exception as exc:  # noqa: BLE001
            raise ConversionError(
                "Microsoft Excel is not installed or is not COM-accessible."
            ) from exc
        try:
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False
            excel.AskToUpdateLinks = False
            excel.EnableEvents = False
        except Exception:  # noqa: BLE001
            pass
        return excel

    @staticmethod
    def _spawn_powerpoint():
        """
        Launch PowerPoint via DispatchEx. PowerPoint can't always be made
        Visible=False (some versions throw), so we tolerate either case
        and rely on WithWindow=False on Presentations.Open instead.
        """
        try:
            import win32com.client  # type: ignore
        except ImportError as exc:
            raise ConversionError("pywin32 is not installed.") from exc
        try:
            ppt = win32com.client.DispatchEx("PowerPoint.Application")
        except Exception as exc:  # noqa: BLE001
            raise ConversionError(
                "Microsoft PowerPoint is not installed or is not COM-accessible."
            ) from exc
        try:
            ppt.DisplayAlerts = 1  # ppAlertsNone
        except Exception:  # noqa: BLE001
            pass
        return ppt

    @staticmethod
    def _safe_close_workbook(wb) -> None:
        if wb is None:
            return
        try:
            wb.Close(SaveChanges=False)
        except Exception:  # noqa: BLE001
            pass

    @staticmethod
    def _safe_close_presentation(pres) -> None:
        if pres is None:
            return
        try:
            pres.Close()
        except Exception:  # noqa: BLE001
            pass

    @staticmethod
    def _suppress_pdf_prompt(word) -> None:
        """
        Word shows a one-time "Word will now convert your PDF…" dialog
        per Word version. Set the registry flag to suppress it. Best
        effort — silently ignore if it fails.
        """
        try:
            import winreg  # type: ignore
        except ImportError:
            return
        try:
            version = str(word.Version)  # e.g. "16.0"
        except Exception:  # noqa: BLE001
            version = "16.0"
        try:
            key_path = rf"Software\Microsoft\Office\{version}\Word\Options"
            with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, key_path,
                                    0, winreg.KEY_SET_VALUE) as k:
                winreg.SetValueEx(k, "DisableConvertPdfWarning", 0,
                                  winreg.REG_DWORD, 1)
        except Exception:  # noqa: BLE001
            pass

    @staticmethod
    def _safe_close(doc) -> None:
        if doc is None:
            return
        try:
            doc.Close(SaveChanges=WdConst.wdDoNotSaveChanges)
        except Exception:  # noqa: BLE001
            pass

    @staticmethod
    def _safe_quit(app) -> None:
        """Quit any Office application — Word takes SaveChanges, others don't."""
        if app is None:
            return
        try:
            app.Quit(SaveChanges=WdConst.wdDoNotSaveChanges)
            return
        except Exception:  # noqa: BLE001 — some apps reject the kwarg
            pass
        try:
            app.Quit()
        except Exception:  # noqa: BLE001
            pass

    @staticmethod
    def _init_com() -> None:
        if sys.platform != "win32":
            return
        try:
            import pythoncom  # type: ignore
            pythoncom.CoInitialize()
        except Exception as exc:  # noqa: BLE001
            logger.warning("CoInitialize failed: %s", exc)

    @staticmethod
    def _uninit_com() -> None:
        if sys.platform != "win32":
            return
        try:
            import pythoncom  # type: ignore
            pythoncom.CoUninitialize()
        except Exception:  # noqa: BLE001
            pass

    # ------------------------------------------------------------------
    # Utilities
    # ------------------------------------------------------------------
    @staticmethod
    def _validate_ext(path: Path, allowed: set[str], label: str) -> None:
        ext = path.suffix.lower()
        if ext not in allowed:
            raise ConversionError(
                f"Unsupported file type {ext!r} for {label} conversion. "
                f"Allowed: {sorted(allowed)}"
            )

    @staticmethod
    def _safe_stem(stem: str) -> str:
        bad = '<>:"/\\|?*'
        return "".join(c for c in stem if c not in bad).strip().rstrip(".")

    def cleanup_file(self, path: Path) -> None:
        try:
            Path(path).unlink(missing_ok=True)
        except Exception as exc:  # noqa: BLE001
            logger.warning("Failed to delete %s: %s", path, exc)

    def purge_workspace(self, older_than_seconds: int = 0) -> int:
        now = time.time()
        removed = 0
        for f in self.workspace.iterdir():
            if not f.is_file():
                continue
            if older_than_seconds == 0 or (now - f.stat().st_mtime) > older_than_seconds:
                try:
                    f.unlink()
                    removed += 1
                except OSError:
                    pass
        return removed
