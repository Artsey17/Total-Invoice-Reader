"""Local JSON store, upload archiving, and Excel export with file hyperlinks
for the Total Data Invoice web application.
"""

from __future__ import annotations

import hashlib
import json
import re
import shutil
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any, Optional

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from PIL import Image

from services.classifier import classify_and_extract
from services.models import OcrAvailability
from services.ocr_engine import ocr_image_file
from services.pdf_reader import read_pdf_document

SUPPORTED_WEB_EXTENSIONS = (".pdf", ".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff")
FORMULA_PREFIXES = ("=", "+", "-", "@")
STANDARD_PAYMENT_METHODS = ("QRIS", "TUNAI", "TRANSFER BANK")

# Real-world receipt & document columns prioritized up front.
WEB_EXCEL_COLUMNS = (
    "id",
    "created_at",
    "transaction_date",
    "merchant_name",
    "document_type",
    "payment_method",
    "items_summary",
    "spend_idr",
    "total_idr",
    "amount_idr",
    "opening_balance_idr",
    "total_income_idr",
    "total_expense_idr",
    "ending_balance_idr",
    "unpaid_total_idr",
    "paid_total_idr",
    "notes",
    "status",
    "reason",
    "filename",
    "open_file",
)

NUMERIC_COLUMNS = {
    "spend_idr",
    "total_idr",
    "amount_idr",
    "opening_balance_idr",
    "total_income_idr",
    "total_expense_idr",
    "ending_balance_idr",
    "unpaid_total_idr",
    "paid_total_idr",
}


def effective_spend_idr(rec: dict[str, Any]) -> Optional[float | int]:
    """Return positive spending amount for dashboard & Excel totals.

    Uses total_idr for invoices/receipts, abs(amount_idr) for outgoing payment
    receipts, or total_expense_idr for bank statements.
    """
    for key in ("total_idr", "amount_idr", "total_expense_idr"):
        raw = rec.get(key)
        if raw is not None and raw != "":
            val = abs(float(raw))
            return int(val) if val.is_integer() else round(val, 2)
    return None


def compute_spending_summary(records: list[dict[str, Any]]) -> dict[str, Any]:
    """Aggregate total spending overall and per payment method (QRIS, TUNAI, TRANSFER BANK, LAINNYA)."""
    buckets: dict[str, dict[str, Any]] = {
        "QRIS": {"count": 0, "total_idr": 0.0},
        "TUNAI": {"count": 0, "total_idr": 0.0},
        "TRANSFER BANK": {"count": 0, "total_idr": 0.0},
        "LAINNYA": {"count": 0, "total_idr": 0.0},
    }
    grand_total = 0.0
    counted_docs = 0

    for rec in records:
        spend = effective_spend_idr(rec)
        if spend is None:
            continue
        method = str(rec.get("payment_method") or "").strip().upper()
        if method == "TRANSFER":
            method = "TRANSFER BANK"
        if method not in STANDARD_PAYMENT_METHODS:
            method = "LAINNYA"
        buckets[method]["count"] += 1
        buckets[method]["total_idr"] += float(spend)
        grand_total += float(spend)
        counted_docs += 1

    # Normalize integer totals cleanly
    for info in buckets.values():
        val = round(info["total_idr"], 2)
        info["total_idr"] = int(val) if val.is_integer() else val
    grand_val = round(grand_total, 2)

    return {
        "total_documents": len(records),
        "counted_transactions": counted_docs,
        "grand_total_idr": int(grand_val) if grand_val.is_integer() else grand_val,
        "by_method": buckets,
    }


def compute_bytes_sha256(payload: bytes) -> str:
    """Return hex SHA-256 digest of uploaded file bytes for duplicate detection."""
    return hashlib.sha256(payload).hexdigest()


def upsert_record(
    records: list[dict[str, Any]],
    new_record: dict[str, Any],
    allow_duplicate: bool = False,
) -> tuple[list[dict[str, Any]], str]:
    """Insert new_record or update an existing record with the same file_hash.

    Returns (updated_records, action) where action is "inserted" or "updated".
    """
    file_hash = new_record.get("file_hash") or ""
    if file_hash and not allow_duplicate:
        for idx, existing in enumerate(records):
            if existing.get("file_hash") == file_hash:
                # Preserve original ID so Excel/JSON history stays stable.
                merged = dict(new_record)
                if existing.get("id"):
                    merged["id"] = existing["id"]
                updated = list(records)
                updated[idx] = merged
                return (updated, "updated")

    return (list(records) + [new_record], "inserted")


def sanitize_filename(original_name: str) -> str:
    """Keep only safe filename characters and preserve the lowercase extension."""
    base = Path(original_name).name
    stem = re.sub(r"[^A-Za-z0-9._-]+", "_", Path(base).stem).strip("._") or "document"
    ext = Path(base).suffix.lower()
    return f"{stem}{ext}"


def save_uploaded_bytes(original_name: str, payload: bytes, uploads_dir: Path) -> Path:
    """Save an uploaded file into uploads_dir with a unique timestamped filename."""
    uploads_dir.mkdir(parents=True, exist_ok=True)
    clean_name = sanitize_filename(original_name)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    unique_name = f"{stamp}_{uuid.uuid4().hex[:6]}_{clean_name}"
    dest = uploads_dir / unique_name
    dest.write_bytes(payload)
    return dest


def _empty_draft(file_path: Path, fmt: str, read_method: str, status: str, reason: str) -> dict[str, Any]:
    return {
        "filename": file_path.name,
        "saved_path": str(file_path),
        "format": fmt,
        "read_method": read_method,
        "document_type": "UNKNOWN",
        "merchant_name": "",
        "transaction_date": "",
        "payment_method": "",
        "items": [],
        "items_summary": "",
        "total_idr": None,
        "amount_idr": None,
        "opening_balance_idr": None,
        "total_income_idr": None,
        "total_expense_idr": None,
        "ending_balance_idr": None,
        "unpaid_total_idr": None,
        "paid_total_idr": None,
        "notes": "",
        "status": status,
        "reason": reason,
    }


def analyze_uploaded_file(
    file_path: Path,
    ocr_availability: OcrAvailability,
    temp_root: Path,
) -> dict[str, Any]:
    """Run local PDF/OCR extraction and classification on an archived upload.

    Supports PDF, JPG/JPEG, PNG, plus WEBP/BMP/TIFF via temporary PNG normalization.
    """
    ext = file_path.suffix.lower()
    if ext == ".pdf":
        fmt = "PDF"
        read_res = read_pdf_document(
            file_path,
            ocr_availability=ocr_availability,
            temp_root=temp_root,
        )
    elif ext in (".jpg", ".jpeg", ".png"):
        fmt = "JPG" if ext in (".jpg", ".jpeg") else "PNG"
        read_res = ocr_image_file(
            file_path,
            availability=ocr_availability,
            temp_root=temp_root,
        )
    elif ext in (".webp", ".bmp", ".tif", ".tiff"):
        fmt = ext.lstrip(".").upper()
        run_dir = temp_root / f"norm_{uuid.uuid4().hex[:10]}"
        norm_png = run_dir / "normalized.png"
        try:
            run_dir.mkdir(parents=True, exist_ok=True)
            with Image.open(file_path) as img:
                img.convert("RGB").save(norm_png, format="PNG")
            read_res = ocr_image_file(
                norm_png,
                availability=ocr_availability,
                temp_root=temp_root,
            )
        except Exception:
            return _empty_draft(file_path, fmt, "NONE", "ERROR", "IMAGE_UNREADABLE")
        finally:
            shutil.rmtree(run_dir, ignore_errors=True)
    else:
        return _empty_draft(file_path, ext.lstrip(".").upper() or "UNKNOWN", "NONE", "ERROR", "UNSUPPORTED_FORMAT")

    if read_res.status_override == "ERROR":
        return _empty_draft(file_path, fmt, read_res.read_method, "ERROR", read_res.reason or "PROCESSING_ERROR")

    if read_res.status_override == "NEEDS_REVIEW" and not read_res.text:
        return _empty_draft(file_path, fmt, read_res.read_method, "NEEDS_REVIEW", read_res.reason or "NO_READABLE_TEXT")

    cls = classify_and_extract(read_res.text)
    status = "NEEDS_REVIEW" if read_res.status_override == "NEEDS_REVIEW" else cls.status
    reason = read_res.reason if read_res.status_override == "NEEDS_REVIEW" else cls.reason
    items_list = list(cls.items)

    return {
        "filename": file_path.name,
        "saved_path": str(file_path),
        "format": fmt,
        "read_method": read_res.read_method,
        "document_type": cls.document_type,
        "merchant_name": cls.merchant_name,
        "transaction_date": cls.transaction_date,
        "payment_method": cls.payment_method,
        "items": items_list,
        "items_summary": "; ".join(items_list),
        "total_idr": cls.total_idr,
        "amount_idr": cls.amount_idr,
        "opening_balance_idr": cls.opening_balance_idr,
        "total_income_idr": cls.total_income_idr,
        "total_expense_idr": cls.total_expense_idr,
        "ending_balance_idr": cls.ending_balance_idr,
        "unpaid_total_idr": cls.unpaid_total_idr,
        "paid_total_idr": cls.paid_total_idr,
        "notes": "",
        "status": status,
        "reason": reason,
    }


def load_records(json_path: Path) -> list[dict[str, Any]]:
    """Load saved invoice/document records from local JSON storage."""
    if not json_path.exists():
        return []
    try:
        data = json.loads(json_path.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except (OSError, json.JSONDecodeError):
        return []


def save_records(records: list[dict[str, Any]], json_path: Path) -> Path:
    """Persist records list as pretty-printed UTF-8 JSON."""
    json_path.parent.mkdir(parents=True, exist_ok=True)
    json_path.write_text(json.dumps(records, indent=2, ensure_ascii=False), encoding="utf-8")
    return json_path


def _safe_excel_text(value: Any) -> str:
    """Return literal text that Excel will not interpret as a formula."""
    text = "" if value is None else str(value)
    if text.startswith(FORMULA_PREFIXES):
        return "'" + text
    return text


def export_records_to_excel(
    records: list[dict[str, Any]],
    excel_path: Path,
    uploads_dir: Optional[Path] = None,
) -> Path:
    """Export all JSON records to a formatted .xlsx workbook with clickable file links."""
    excel_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Total Data Invoice"

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E5F", end_color="1F4E5F", fill_type="solid")
    link_font = Font(name="Calibri", size=11, color="0563C1", underline="single")

    for col_idx, header in enumerate(WEB_EXCEL_COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row_idx, rec in enumerate(records, start=2):
        for col_idx, col_name in enumerate(WEB_EXCEL_COLUMNS, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)

            if col_name == "open_file":
                rel_link = rec.get("relative_file_link") or ""
                if not rel_link and uploads_dir is not None and rec.get("filename"):
                    candidate = uploads_dir / str(rec["filename"])
                    if candidate.exists():
                        rel_link = f"../data/uploads/{candidate.name}"
                if rel_link:
                    cell.value = "Buka File"
                    cell.hyperlink = rel_link.replace("\\", "/")
                    cell.font = link_font
                else:
                    cell.value = ""
                continue

            val = rec.get(col_name)
            if col_name == "spend_idr":
                val = effective_spend_idr(rec)
            elif col_name == "items_summary" and not val and isinstance(rec.get("items"), list):
                val = "; ".join(str(i) for i in rec["items"])

            if col_name in NUMERIC_COLUMNS:
                if val is None or val == "":
                    cell.value = None
                else:
                    num = float(val)
                    if num.is_integer():
                        cell.value = int(num)
                        cell.number_format = "#,##0"
                    else:
                        cell.value = round(num, 2)
                        cell.number_format = "#,##0.00"
            else:
                cell.value = _safe_excel_text(val)

    col_widths = {
        "A": 12, "B": 20, "C": 18, "D": 24, "E": 18, "F": 16,
        "G": 44, "H": 16, "I": 16, "J": 16, "K": 18, "L": 18,
        "M": 18, "N": 18, "O": 16, "P": 16, "Q": 24, "R": 14,
        "S": 24, "T": 34, "U": 14,
    }
    for letter, width in col_widths.items():
        ws.column_dimensions[letter].width = width

    ws.freeze_panes = "A2"

    # ------------------------------------------------------------------
    # Sheet 2: Ringkasan Dashboard (dynamic Excel SUM/SUMIF/COUNTIF)
    # ------------------------------------------------------------------
    ws_dash = wb.create_sheet(title="Ringkasan Dashboard")
    last_row = max(2, len(records) + 1)
    bold_font = Font(name="Calibri", size=11, bold=True)
    title_font = Font(name="Calibri", size=13, bold=True, color="1F4E5F")
    total_fill = PatternFill(start_color="E6F2F5", end_color="E6F2F5", fill_type="solid")

    ws_dash["A1"] = "RINGKASAN TOTAL PEMBELANJAAN"
    ws_dash["A1"].font = title_font

    dash_headers = ("Metode Pembayaran", "Jumlah Transaksi", "Total Pembelanjaan (IDR)")
    for idx, h in enumerate(dash_headers, start=1):
        c = ws_dash.cell(row=3, column=idx, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center")

    # Payment method column on Sheet 1 is F, effective spend column is H.
    sheet_ref = "'Total Data Invoice'"
    for offset, method in enumerate(STANDARD_PAYMENT_METHODS, start=4):
        ws_dash.cell(row=offset, column=1, value=method)
        ws_dash.cell(
            row=offset,
            column=2,
            value=f'=COUNTIF({sheet_ref}!$F$2:$F${last_row},"{method}")',
        ).number_format = "#,##0"
        c_sum = ws_dash.cell(
            row=offset,
            column=3,
            value=f'=SUMIF({sheet_ref}!$F$2:$F${last_row},"{method}",{sheet_ref}!$H$2:$H${last_row})',
        )
        c_sum.number_format = "#,##0"

    # Row 7: LAINNYA / Belum Dipilih
    ws_dash.cell(row=7, column=1, value="LAINNYA / BELUM DIPILIH")
    ws_dash.cell(
        row=7,
        column=2,
        value=f"=COUNTA({sheet_ref}!$A$2:$A${last_row})-SUM(B4:B6)",
    ).number_format = "#,##0"
    ws_dash.cell(
        row=7,
        column=3,
        value=f"=SUM({sheet_ref}!$H$2:$H${last_row})-SUM(C4:C6)",
    ).number_format = "#,##0"

    # Row 8: Grand Total Keseluruhan
    ws_dash.cell(row=8, column=1, value="TOTAL KESELURUHAN").font = bold_font
    c_cnt_tot = ws_dash.cell(row=8, column=2, value="=SUM(B4:B7)")
    c_cnt_tot.font = bold_font
    c_cnt_tot.number_format = "#,##0"
    c_sum_tot = ws_dash.cell(row=8, column=3, value=f"=SUM({sheet_ref}!$H$2:$H${last_row})")
    c_sum_tot.font = bold_font
    c_sum_tot.number_format = "#,##0"
    for col_i in (1, 2, 3):
        ws_dash.cell(row=8, column=col_i).fill = total_fill

    ws_dash.column_dimensions["A"].width = 28
    ws_dash.column_dimensions["B"].width = 20
    ws_dash.column_dimensions["C"].width = 28

    wb.save(excel_path)
    return excel_path
