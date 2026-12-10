"""PDF reading with per-page embedded text extraction and local OCR fallback."""

from __future__ import annotations

import shutil
import uuid
from pathlib import Path
from typing import Callable, Optional

import pymupdf

from services.models import DocumentReadResult, OcrAvailability
from services.ocr_engine import DEFAULT_OCR_TIMEOUT_SECONDS, ocr_image_file

DEFAULT_MAX_PDF_PAGES = 50
DEFAULT_RENDER_DPI = 300
DEFAULT_MIN_USABLE_ALNUM = 20


def has_usable_text(text: str, min_alnum: int = DEFAULT_MIN_USABLE_ALNUM) -> bool:
    """Return True when extracted page text contains enough alphanumeric characters."""
    alnum_count = sum(1 for ch in text if ch.isalnum())
    return alnum_count >= min_alnum


def extract_visual_page_text(page: pymupdf.Page, y_tolerance: float = 6.0) -> str:
    """Reconstruct visual left-to-right rows from PyMuPDF word coordinates.

    Multi-column PDFs (such as bank statements) often store labels and values in
    separate stream blocks. Grouping words by their Y-midpoint keeps each label
    aligned on the same line as its corresponding amount.
    """
    words = page.get_text("words")
    if not words:
        return (page.get_text("text") or "").strip()

    rows: list[list[object]] = []
    for word in sorted(words, key=lambda w: (w[1], w[0])):
        x0, y0, _, y1, token = word[0], word[1], word[2], word[3], word[4]
        y_mid = (y0 + y1) / 2.0
        placed = False
        for row in rows:
            if abs(row[0] - y_mid) <= y_tolerance:
                row[1].append((x0, token))
                placed = True
                break
        if not placed:
            rows.append([y_mid, [(x0, token)]])

    lines = [
        " ".join(tok for _, tok in sorted(row[1], key=lambda item: item[0]))
        for row in sorted(rows, key=lambda r: r[0])
    ]
    return "\n".join(lines).strip()


def read_pdf_document(
    pdf_path: Path,
    ocr_availability: OcrAvailability,
    temp_root: Path,
    max_pages: int = DEFAULT_MAX_PDF_PAGES,
    render_dpi: int = DEFAULT_RENDER_DPI,
    min_usable_alnum: int = DEFAULT_MIN_USABLE_ALNUM,
    ocr_timeout_seconds: int = DEFAULT_OCR_TIMEOUT_SECONDS,
    ocr_fn: Callable[..., DocumentReadResult] = ocr_image_file,
) -> DocumentReadResult:
    """Read a PDF page by page, using local OCR only for pages without usable text."""
    try:
        document = pymupdf.open(pdf_path)
    except Exception:
        return DocumentReadResult(
            text="",
            read_method="NONE",
            status_override="ERROR",
            reason="PDF_UNREADABLE",
        )

    run_temp_dir: Optional[Path] = None
    created_files: list[Path] = []

    try:
        if getattr(document, "needs_pass", False):
            return DocumentReadResult(
                text="",
                read_method="NONE",
                status_override="ERROR",
                reason="PDF_ENCRYPTED",
            )

        page_count = len(document)
        if page_count == 0:
            return DocumentReadResult(
                text="",
                read_method="NONE",
                status_override="ERROR",
                reason="PDF_EMPTY",
            )
        if page_count > max_pages:
            return DocumentReadResult(
                text="",
                read_method="NONE",
                status_override="ERROR",
                reason="PDF_PAGE_LIMIT_EXCEEDED",
            )

        page_texts: list[str] = []
        pages_text = 0
        pages_ocr = 0
        ocr_missing_pages = 0
        ocr_failed_reason = ""

        for page_index in range(page_count):
            page = document.load_page(page_index)
            embedded = extract_visual_page_text(page)

            if has_usable_text(embedded, min_alnum=min_usable_alnum):
                page_texts.append(embedded)
                pages_text += 1
                continue

            # Page lacks usable embedded text: render locally and OCR only this page.
            if not ocr_availability.available:
                ocr_missing_pages += 1
                continue

            if run_temp_dir is None:
                run_temp_dir = temp_root / f"run_{uuid.uuid4().hex[:12]}"
                run_temp_dir.mkdir(parents=True, exist_ok=True)

            rendered_path = run_temp_dir / f"page_{page_index + 1:04d}.png"
            pixmap = page.get_pixmap(dpi=render_dpi, alpha=False)
            pixmap.save(str(rendered_path))
            created_files.append(rendered_path)

            ocr_res = ocr_fn(
                rendered_path,
                ocr_availability,
                timeout_seconds=ocr_timeout_seconds,
            )
            if ocr_res.text:
                page_texts.append(ocr_res.text)
                pages_ocr += 1
            elif ocr_res.reason and not ocr_failed_reason:
                ocr_failed_reason = ocr_res.reason

        combined_text = "\n\n".join(page_texts).strip()

        if pages_text > 0 and pages_ocr > 0:
            read_method = "MIXED"
        elif pages_text > 0:
            read_method = "PDF_TEXT"
        elif pages_ocr > 0:
            read_method = "OCR"
        else:
            read_method = "NONE"

        if not combined_text:
            if ocr_missing_pages > 0:
                return DocumentReadResult(
                    text="",
                    read_method="NONE",
                    status_override="NEEDS_REVIEW",
                    reason=ocr_availability.reason or "OCR_UNAVAILABLE",
                    pages_total=page_count,
                    pages_text=pages_text,
                    pages_ocr=pages_ocr,
                )
            return DocumentReadResult(
                text="",
                read_method=read_method,
                status_override="NEEDS_REVIEW",
                reason=ocr_failed_reason or "NO_READABLE_TEXT",
                pages_total=page_count,
                pages_text=pages_text,
                pages_ocr=pages_ocr,
            )

        if ocr_missing_pages > 0:
            return DocumentReadResult(
                text=combined_text,
                read_method=read_method,
                status_override="NEEDS_REVIEW",
                reason="PARTIAL_OCR_UNAVAILABLE",
                pages_total=page_count,
                pages_text=pages_text,
                pages_ocr=pages_ocr,
            )

        return DocumentReadResult(
            text=combined_text,
            read_method=read_method,
            pages_total=page_count,
            pages_text=pages_text,
            pages_ocr=pages_ocr,
        )

    except Exception:
        return DocumentReadResult(
            text="",
            read_method="NONE",
            status_override="ERROR",
            reason="PDF_PROCESSING_ERROR",
        )
    finally:
        document.close()
        for temp_file in created_files:
            try:
                if temp_file.exists():
                    temp_file.unlink()
            except OSError:
                pass
        if run_temp_dir is not None:
            try:
                shutil.rmtree(run_temp_dir, ignore_errors=True)
            except OSError:
                pass
