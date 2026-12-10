"""Local OCR MVP CLI for Total Invoice Reader.

Pipeline:
CLI -> validate selections -> select reading method -> classify & validate -> build records -> write Excel.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Optional

from services.classifier import classify_and_extract
from services.excel_writer import resolve_non_overwriting_output_path, write_results_workbook
from services.input_validator import select_batch_inputs
from services.models import BatchRecord, DocumentReadResult, OcrAvailability, SelectedInput
from services.ocr_engine import (
    DEFAULT_OCR_TIMEOUT_SECONDS,
    check_ocr_availability,
    ocr_image_file,
)
from services.pdf_reader import DEFAULT_MAX_PDF_PAGES, read_pdf_document

PROJECT_ROOT = Path(__file__).resolve().parent
DEFAULT_INPUT_DIR = PROJECT_ROOT / "data" / "samples"
DEFAULT_OUTPUT_DIR = PROJECT_ROOT / "output"
DEFAULT_TEMP_DIR = PROJECT_ROOT / ".tmp_ocr"


def process_single_input(
    item: SelectedInput,
    ocr_availability: OcrAvailability,
    temp_root: Path,
    max_pages: int = DEFAULT_MAX_PDF_PAGES,
    ocr_timeout_seconds: int = DEFAULT_OCR_TIMEOUT_SECONDS,
) -> BatchRecord:
    """Read, classify, and convert one validated input into a BatchRecord.

    Never raises for per-file read/processing errors so the rest of the batch continues.
    """
    try:
        if item.format == "PDF":
            read_result: DocumentReadResult = read_pdf_document(
                item.path,
                ocr_availability=ocr_availability,
                temp_root=temp_root,
                max_pages=max_pages,
                ocr_timeout_seconds=ocr_timeout_seconds,
            )
        else:
            read_result = ocr_image_file(
                item.path,
                availability=ocr_availability,
                timeout_seconds=ocr_timeout_seconds,
                temp_root=temp_root,
            )
    except Exception:
        return BatchRecord(
            filename=item.filename,
            format=item.format,
            read_method="NONE",
            document_type="UNKNOWN",
            merchant_name="",
            transaction_date="",
            payment_method="",
            items_summary="",
            total_idr=None,
            amount_idr=None,
            opening_balance_idr=None,
            total_income_idr=None,
            total_expense_idr=None,
            ending_balance_idr=None,
            unpaid_total_idr=None,
            paid_total_idr=None,
            status="ERROR",
            reason="UNEXPECTED_PROCESSING_ERROR",
        )

    if read_result.status_override == "ERROR":
        return BatchRecord(
            filename=item.filename,
            format=item.format,
            read_method=read_result.read_method,
            document_type="UNKNOWN",
            merchant_name="",
            transaction_date="",
            payment_method="",
            items_summary="",
            total_idr=None,
            amount_idr=None,
            opening_balance_idr=None,
            total_income_idr=None,
            total_expense_idr=None,
            ending_balance_idr=None,
            unpaid_total_idr=None,
            paid_total_idr=None,
            status="ERROR",
            reason=read_result.reason or "PROCESSING_ERROR",
        )

    if read_result.status_override == "NEEDS_REVIEW" and not read_result.text:
        return BatchRecord(
            filename=item.filename,
            format=item.format,
            read_method=read_result.read_method,
            document_type="UNKNOWN",
            merchant_name="",
            transaction_date="",
            payment_method="",
            items_summary="",
            total_idr=None,
            amount_idr=None,
            opening_balance_idr=None,
            total_income_idr=None,
            total_expense_idr=None,
            ending_balance_idr=None,
            unpaid_total_idr=None,
            paid_total_idr=None,
            status="NEEDS_REVIEW",
            reason=read_result.reason or "NO_READABLE_TEXT",
        )

    classification = classify_and_extract(read_result.text)
    items_summary = "; ".join(classification.items)

    # Preserve partial OCR warning if some PDF pages could not be OCR'd.
    if read_result.status_override == "NEEDS_REVIEW":
        return BatchRecord(
            filename=item.filename,
            format=item.format,
            read_method=read_result.read_method,
            document_type=classification.document_type,
            merchant_name=classification.merchant_name,
            transaction_date=classification.transaction_date,
            payment_method=classification.payment_method,
            items_summary=items_summary,
            total_idr=classification.total_idr,
            amount_idr=classification.amount_idr,
            opening_balance_idr=classification.opening_balance_idr,
            total_income_idr=classification.total_income_idr,
            total_expense_idr=classification.total_expense_idr,
            ending_balance_idr=classification.ending_balance_idr,
            unpaid_total_idr=classification.unpaid_total_idr,
            paid_total_idr=classification.paid_total_idr,
            status="NEEDS_REVIEW",
            reason=read_result.reason or classification.reason,
        )

    return BatchRecord(
        filename=item.filename,
        format=item.format,
        read_method=read_result.read_method,
        document_type=classification.document_type,
        merchant_name=classification.merchant_name,
        transaction_date=classification.transaction_date,
        payment_method=classification.payment_method,
        items_summary=items_summary,
        total_idr=classification.total_idr,
        amount_idr=classification.amount_idr,
        opening_balance_idr=classification.opening_balance_idr,
        total_income_idr=classification.total_income_idr,
        total_expense_idr=classification.total_expense_idr,
        ending_balance_idr=classification.ending_balance_idr,
        unpaid_total_idr=classification.unpaid_total_idr,
        paid_total_idr=classification.paid_total_idr,
        status=classification.status,
        reason=classification.reason,
    )


def run_batch(
    input_dir: Path,
    output_dir: Path = DEFAULT_OUTPUT_DIR,
    explicit_output: Optional[Path] = None,
    pdf: Optional[str] = None,
    jpg: Optional[str] = None,
    png: Optional[str] = None,
    tesseract_cmd: Optional[str] = None,
    tessdata_dir: Optional[str] = None,
    max_pages: int = DEFAULT_MAX_PDF_PAGES,
    ocr_timeout_seconds: int = DEFAULT_OCR_TIMEOUT_SECONDS,
    temp_root: Path = DEFAULT_TEMP_DIR,
) -> tuple[Path, list[BatchRecord], OcrAvailability]:
    """Execute the full local batch pipeline and write one Excel workbook."""
    selected_inputs = select_batch_inputs(
        input_dir=input_dir,
        pdf=pdf,
        jpg=jpg,
        png=png,
    )
    ocr_availability = check_ocr_availability(
        tesseract_path=tesseract_cmd,
        tessdata_dir=tessdata_dir,
    )
    output_path = resolve_non_overwriting_output_path(
        output_dir=output_dir,
        explicit_output=explicit_output,
    )

    records: list[BatchRecord] = []
    for item in selected_inputs:
        record = process_single_input(
            item=item,
            ocr_availability=ocr_availability,
            temp_root=temp_root,
            max_pages=max_pages,
            ocr_timeout_seconds=ocr_timeout_seconds,
        )
        records.append(record)

    write_results_workbook(records, output_path)
    return (output_path, records, ocr_availability)


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Total Invoice Reader (Local OCR): process 1 PDF, 1 JPG/JPEG, and 1 PNG into one Excel workbook."
    )
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=DEFAULT_INPUT_DIR,
        help="Input directory containing the selected PDF, JPG/JPEG, and PNG (default: data/samples).",
    )
    parser.add_argument("--pdf", type=str, default=None, help="Explicit PDF filename/path inside input-dir.")
    parser.add_argument("--jpg", type=str, default=None, help="Explicit JPG/JPEG filename/path inside input-dir.")
    parser.add_argument("--png", type=str, default=None, help="Explicit PNG filename/path inside input-dir.")
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="Optional explicit .xlsx filename/path under output/. Never overwrites an existing file.",
    )
    parser.add_argument("--tesseract-cmd", type=str, default=None, help="Optional path to tesseract.exe.")
    parser.add_argument("--tessdata-dir", type=str, default=None, help="Optional path to tessdata directory.")
    parser.add_argument("--max-pages", type=int, default=DEFAULT_MAX_PDF_PAGES, help="Maximum PDF pages allowed.")
    parser.add_argument(
        "--ocr-timeout",
        type=int,
        default=DEFAULT_OCR_TIMEOUT_SECONDS,
        help="Per-image/page OCR timeout in seconds.",
    )
    parser.add_argument(
        "--check-ocr",
        action="store_true",
        help="Check local Tesseract OCR executable and language data, then exit.",
    )
    return parser


def main(argv: Optional[list[str]] = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    if args.check_ocr:
        avail = check_ocr_availability(
            tesseract_path=args.tesseract_cmd,
            tessdata_dir=args.tessdata_dir,
        )
        print(f"OCR Available : {avail.available}")
        print(f"Executable    : {avail.executable or 'NOT FOUND'}")
        print(f"Version       : {avail.version or 'N/A'}")
        print(f"Languages     : {', '.join(avail.languages) if avail.languages else 'NONE'}")
        print(f"Selected Lang : {avail.preferred_lang or 'NONE'}")
        if avail.reason:
            print(f"Reason        : {avail.reason}")
        return 0 if avail.available else 1

    try:
        output_path, records, avail = run_batch(
            input_dir=args.input_dir,
            output_dir=DEFAULT_OUTPUT_DIR,
            explicit_output=args.output,
            pdf=args.pdf,
            jpg=args.jpg,
            png=args.png,
            tesseract_cmd=args.tesseract_cmd,
            tessdata_dir=args.tessdata_dir,
            max_pages=args.max_pages,
            ocr_timeout_seconds=args.ocr_timeout,
        )
    except (FileNotFoundError, FileExistsError, ValueError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2

    print("TOTAL INVOICE READER - BATCH SUMMARY")
    print(f"OCR Engine : {'READY (' + (avail.preferred_lang or '') + ')' if avail.available else 'UNAVAILABLE (' + avail.reason + ')'}")
    print(f"Workbook   : {output_path.name}")
    print("-" * 72)
    for rec in records:
        extras = []
        if rec.total_idr is not None:
            extras.append(f"total_idr={rec.total_idr}")
        if rec.amount_idr is not None:
            extras.append(f"amount_idr={rec.amount_idr}")
        if rec.opening_balance_idr is not None:
            extras.append(f"opening={rec.opening_balance_idr}")
        if rec.total_income_idr is not None:
            extras.append(f"income={rec.total_income_idr}")
        if rec.total_expense_idr is not None:
            extras.append(f"expense={rec.total_expense_idr}")
        if rec.ending_balance_idr is not None:
            extras.append(f"ending={rec.ending_balance_idr}")
        if rec.unpaid_total_idr is not None:
            extras.append(f"unpaid={rec.unpaid_total_idr}")
        if rec.paid_total_idr is not None:
            extras.append(f"paid={rec.paid_total_idr}")
        amounts_str = ", ".join(extras) if extras else "no_amounts"
        print(
            f"{rec.filename} | {rec.format} | {rec.read_method} | "
            f"{rec.document_type} | {amounts_str} | {rec.status} | {rec.reason}"
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
