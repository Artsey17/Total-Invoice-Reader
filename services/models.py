"""Shared data structures for the Total Invoice Reader local OCR pipeline."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Optional, Union

NumericAmount = Union[int, float]


@dataclass(frozen=True)
class SelectedInput:
    """Validated input file belonging to the local batch."""

    path: Path
    filename: str
    format: str  # "PDF", "JPG", or "PNG"


@dataclass(frozen=True)
class OcrAvailability:
    """Status of the local Tesseract OCR executable and language data."""

    available: bool
    executable: Optional[Path]
    version: Optional[str]
    languages: tuple[str, ...]
    preferred_lang: Optional[str]
    tessdata_dir: Optional[Path] = None
    reason: str = ""


@dataclass(frozen=True)
class DocumentReadResult:
    """Outcome of reading text from a PDF or image input."""

    text: str
    read_method: str  # "PDF_TEXT", "OCR", "MIXED", or "NONE"
    status_override: Optional[str] = None  # "NEEDS_REVIEW" or "ERROR"
    reason: str = ""
    pages_total: int = 1
    pages_text: int = 0
    pages_ocr: int = 0


@dataclass(frozen=True)
class ClassificationResult:
    """Outcome of document classification and real-world receipt/document extraction."""

    document_type: str  # "INVOICE", "LETTER", "PAYMENT_RECEIPT", "BANK_STATEMENT", "PAYMENT_TABLE", or "UNKNOWN"
    total_idr: Optional[int]
    status: str  # "OK" or "NEEDS_REVIEW"
    reason: str
    merchant_name: str = ""
    transaction_date: str = ""
    payment_method: str = ""
    items: tuple[str, ...] = ()
    amount_idr: Optional[int] = None
    opening_balance_idr: Optional[NumericAmount] = None
    total_income_idr: Optional[NumericAmount] = None
    total_expense_idr: Optional[NumericAmount] = None
    ending_balance_idr: Optional[NumericAmount] = None
    unpaid_total_idr: Optional[int] = None
    paid_total_idr: Optional[int] = None


@dataclass(frozen=True)
class BatchRecord:
    """Single output row written to the Excel workbook."""

    filename: str
    format: str
    read_method: str
    document_type: str
    merchant_name: str
    transaction_date: str
    payment_method: str
    items_summary: str
    total_idr: Optional[int]
    amount_idr: Optional[int]
    opening_balance_idr: Optional[NumericAmount]
    total_income_idr: Optional[NumericAmount]
    total_expense_idr: Optional[NumericAmount]
    ending_balance_idr: Optional[NumericAmount]
    unpaid_total_idr: Optional[int]
    paid_total_idr: Optional[int]
    status: str
    reason: str
