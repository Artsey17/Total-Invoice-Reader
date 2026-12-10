"""Unit tests for Total Invoice Reader (Local OCR MVP).

Uses in-memory data, mocks, and pytest tmp_path without creating sample documents
in the repository input directories.
"""

from __future__ import annotations

import zipfile
from pathlib import Path

import openpyxl
import pytest

import cli
from services.classifier import classify_and_extract, extract_invoice_total_idr
from services.excel_writer import (
    EXPECTED_HEADERS,
    read_results_workbook,
    resolve_non_overwriting_output_path,
    write_results_workbook,
)
from services.input_validator import select_batch_inputs, validate_input_file
from services.models import BatchRecord, DocumentReadResult, OcrAvailability, SelectedInput
from services.pdf_reader import read_pdf_document


# ---------------------------------------------------------------------------
# Classifier and invoice total extraction tests
# ---------------------------------------------------------------------------


def test_invoice_extracts_clear_final_total_ignoring_subtotal_and_tax():
    text = (
        "INVOICE #INV-2026-001\n"
        "Jatuh Tempo: 30 April 2026\n"
        "Item A Qty 2 Rp 500.000\n"
        "Subtotal: Rp 1.000.000\n"
        "PPN 11%: Rp 110.000\n"
        "Grand Total: Rp 1.110.000,-\n"
    )
    res = classify_and_extract(text)
    assert res.document_type == "INVOICE"
    assert res.total_idr == 1110000
    assert res.status == "OK"
    assert res.reason == ""


def test_invoice_with_jumlah_tagihan_on_next_line():
    text = (
        "FAKTUR TAGIHAN\n"
        "No. Faktur: FK-099\n"
        "Jumlah Tagihan\n"
        "IDR 2,500,000.00\n"
    )
    res = classify_and_extract(text)
    assert res.document_type == "INVOICE"
    assert res.total_idr == 2500000
    assert res.status == "OK"


def test_invoice_missing_total_stays_blank_and_needs_review():
    text = (
        "INVOICE #INV-2026-002\n"
        "Subtotal: Rp 500.000\n"
        "PPN: Rp 55.000\n"
    )
    res = classify_and_extract(text)
    assert res.document_type == "INVOICE"
    assert res.total_idr is None
    assert res.status == "NEEDS_REVIEW"
    assert res.reason == "TOTAL_MISSING"


def test_invoice_conflicting_totals_stay_blank_and_needs_review():
    text = (
        "INVOICE #INV-2026-003\n"
        "Total: Rp 500.000\n"
        "Grand Total: Rp 550.000\n"
    )
    res = classify_and_extract(text)
    assert res.document_type == "INVOICE"
    assert res.total_idr is None
    assert res.status == "NEEDS_REVIEW"
    assert res.reason == "TOTAL_CONFLICT"


def test_invoice_ambiguous_fractional_or_malformed_total_stays_blank():
    total, reason = extract_invoice_total_idr("Grand Total: Rp 125.000,50")
    assert total is None
    assert reason == "TOTAL_AMBIGUOUS"

    total2, reason2 = extract_invoice_total_idr("Total: Rp 1.50.00")
    assert total2 is None
    assert reason2 == "TOTAL_AMBIGUOUS"


def test_letter_is_ok_without_total():
    text = (
        "SURAT PEMBERITAHUAN\n"
        "Nomor: 012/HRD/IV/2026\n"
        "Perihal: Jadwal Libur Kantor\n"
        "Dengan hormat,\n"
        "Bersama ini kami sampaikan informasi jadwal operasional.\n"
        "Hormat kami,\n"
        "Manajemen\n"
    )
    res = classify_and_extract(text)
    assert res.document_type == "LETTER"
    assert res.total_idr is None
    assert res.status == "OK"
    assert res.reason == ""


def test_bank_statement_extracts_balances_and_reconciles():
    text = (
        "bluAccount e-Statement\n"
        "Saldo Awal / Initial Balance 100.000,50\n"
        "Total Pemasukan / Total Income 500.000,25\n"
        "Total Pengeluaran / Total Expense -200.000,00\n"
        "Saldo Akhir / Ending Balance 400.000,75\n"
    )
    res = classify_and_extract(text)
    assert res.document_type == "BANK_STATEMENT"
    assert res.total_idr is None
    assert res.opening_balance_idr == 100000.5
    assert res.total_income_idr == 500000.25
    assert res.total_expense_idr == 200000
    assert res.ending_balance_idr == 400000.75
    assert res.status == "OK"
    assert res.reason == ""


def test_bank_statement_balance_mismatch_flags_needs_review():
    text = (
        "bluAccount e-Statement\n"
        "Saldo Awal / Initial Balance 100.000,00\n"
        "Total Pemasukan / Total Income 500.000,00\n"
        "Total Pengeluaran / Total Expense -200.000,00\n"
        "Saldo Akhir / Ending Balance 999.999,00\n"
    )
    res = classify_and_extract(text)
    assert res.document_type == "BANK_STATEMENT"
    assert res.status == "NEEDS_REVIEW"
    assert res.reason == "STATEMENT_BALANCE_MISMATCH"


def test_payment_table_extracts_unpaid_and_paid_totals():
    text = (
        "Pembayaran Rutin Kebutuhan Kantor\n"
        "No Bulan Jenis Biaya Tagihan Status\n"
        "1 April Internet Rp 455,000.00 Lunas\n"
        "2 April Air Rp 150,000.00 Belum Lunas\n"
        "--- TABLE_ROWS ---\n"
        "TOTAL Belum Lunas Rp 4,581,509.00 CATATAN :\n"
        "Lunas Rp 455,000.00\n"
    )
    res = classify_and_extract(text)
    assert res.document_type == "PAYMENT_TABLE"
    assert res.total_idr is None
    assert res.unpaid_total_idr == 4581509
    assert res.paid_total_idr == 455000
    assert res.status == "OK"
    assert res.reason == ""


def test_payment_receipt_extracts_minus_amount_into_amount_idr_not_total_idr():
    redacted_text = (
        "Rincian Transaksi\n"
        "Merchant Contoh\n"
        "-Rp55.000\n"
        "ID Transaksi\n"
        "TX-000000-REDACTED\n"
        "Sukses\n"
        "PAN Merchant\n"
        "0000000000000000\n"
    )
    res = classify_and_extract(redacted_text)
    assert res.document_type == "PAYMENT_RECEIPT"
    assert res.total_idr is None
    assert res.amount_idr == -55000
    assert res.status == "OK"
    assert res.reason == ""


def test_payment_receipt_missing_or_conflicting_minus_amount_needs_review():
    missing_text = (
        "Rincian Transaksi\n"
        "ID Transaksi\n"
        "TX-000001-REDACTED\n"
        "Biaya Gratis\n"
    )
    res_missing = classify_and_extract(missing_text)
    assert res_missing.document_type == "PAYMENT_RECEIPT"
    assert res_missing.total_idr is None
    assert res_missing.amount_idr is None
    assert res_missing.status == "NEEDS_REVIEW"
    assert res_missing.reason == "AMOUNT_MISSING"

    conflict_text = (
        "Rincian Transaksi\n"
        "-Rp55.000\n"
        "-Rp60.000\n"
        "ID Transaksi\n"
        "TX-000002-REDACTED\n"
    )
    res_conflict = classify_and_extract(conflict_text)
    assert res_conflict.document_type == "PAYMENT_RECEIPT"
    assert res_conflict.total_idr is None
    assert res_conflict.amount_idr is None
    assert res_conflict.status == "NEEDS_REVIEW"
    assert res_conflict.reason == "AMOUNT_CONFLICT"


# ---------------------------------------------------------------------------
# Batch resilience and per-file error isolation tests
# ---------------------------------------------------------------------------


def test_unreadable_file_does_not_stop_batch(tmp_path: Path):
    good_pdf = tmp_path / "good.pdf"
    corrupt_jpg = tmp_path / "broken.jpg"
    corrupt_png = tmp_path / "broken.png"

    # Build a minimal valid 1-page text PDF in tmp_path via PyMuPDF
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text(
        (72, 72),
        "INVOICE #INV-100\nSubtotal: Rp 100.000\nGrand Total: Rp 100.000\n",
    )
    doc.save(str(good_pdf))
    doc.close()

    corrupt_jpg.write_bytes(b"not-a-valid-jpeg")
    corrupt_png.write_bytes(b"not-a-valid-png")

    avail = OcrAvailability(
        available=False,
        executable=None,
        version=None,
        languages=(),
        preferred_lang=None,
        reason="OCR_UNAVAILABLE",
    )

    records = [
        cli.process_single_input(SelectedInput(good_pdf, good_pdf.name, "PDF"), avail, tmp_path / ".tmp"),
        cli.process_single_input(SelectedInput(corrupt_jpg, corrupt_jpg.name, "JPG"), avail, tmp_path / ".tmp"),
        cli.process_single_input(SelectedInput(corrupt_png, corrupt_png.name, "PNG"), avail, tmp_path / ".tmp"),
    ]

    assert len(records) == 3
    assert records[0].status == "OK"
    assert records[0].read_method == "PDF_TEXT"
    assert records[0].document_type == "INVOICE"
    assert records[0].total_idr == 100000

    assert records[1].status == "ERROR"
    assert records[1].reason == "IMAGE_UNREADABLE"
    assert records[2].status == "ERROR"
    assert records[2].reason == "IMAGE_UNREADABLE"


def test_mixed_pdf_ocrs_only_image_page_and_cleans_temp_files(tmp_path: Path):
    import pymupdf

    mixed_pdf = tmp_path / "mixed.pdf"
    doc = pymupdf.open()
    p1 = doc.new_page()
    p1.insert_text((72, 72), "INVOICE #MIX-01\nBilling details on page one.\n")
    doc.new_page()  # Blank/no-embedded-text page simulates image-only page
    doc.save(str(mixed_pdf))
    doc.close()

    ocr_calls: list[Path] = []

    def fake_ocr(image_path: Path, availability: OcrAvailability, timeout_seconds: int = 30) -> DocumentReadResult:
        ocr_calls.append(image_path)
        assert image_path.exists()
        return DocumentReadResult(
            text="Grand Total: Rp 250.000",
            read_method="OCR",
            pages_total=1,
            pages_ocr=1,
        )

    avail = OcrAvailability(
        available=True,
        executable=Path("tesseract.exe"),
        version="5.4.0",
        languages=("eng",),
        preferred_lang="eng",
    )
    temp_root = tmp_path / ".tmp_ocr"
    res = read_pdf_document(mixed_pdf, avail, temp_root=temp_root, ocr_fn=fake_ocr)

    assert res.read_method == "MIXED"
    assert res.pages_text == 1
    assert res.pages_ocr == 1
    assert len(ocr_calls) == 1  # Page 1 was NOT sent to OCR
    assert "INVOICE #MIX-01" in res.text
    assert "Grand Total: Rp 250.000" in res.text
    # Temporary rendered PNG and run folder were cleaned up
    assert not ocr_calls[0].exists()
    assert not any(temp_root.glob("run_*"))


# ---------------------------------------------------------------------------
# Input validation boundary tests
# ---------------------------------------------------------------------------


def test_input_validator_rejects_path_traversal_and_symlinks(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    in_dir = tmp_path / "inputs"
    in_dir.mkdir()
    outside = tmp_path / "outside.pdf"
    outside.write_bytes(b"%PDF-1.4")

    with pytest.raises(ValueError, match="outside the input directory"):
        validate_input_file(Path("../outside.pdf"), in_dir, "PDF")

    inside = in_dir / "doc.pdf"
    inside.write_bytes(b"%PDF-1.4")
    monkeypatch.setattr("services.input_validator.is_symlink_or_junction", lambda p: p == inside)
    with pytest.raises(ValueError, match="Symlinks and junctions"):
        validate_input_file(inside, in_dir, "PDF")


def test_input_validator_reports_missing_or_multiple_candidates(tmp_path: Path):
    (tmp_path / "a.pdf").write_bytes(b"1")
    (tmp_path / "b.pdf").write_bytes(b"2")
    with pytest.raises(ValueError, match="Multiple PDF candidates"):
        select_batch_inputs(tmp_path)


# ---------------------------------------------------------------------------
# Excel writer and reader tests
# ---------------------------------------------------------------------------


def test_receipt_extracts_merchant_date_payment_method_items_and_total():
    text = (
        "APOTEK EMBUN\n"
        "STRUK PEMBELIAN\n"
        "No. struk AP-261210-027\n"
        "Tanggal 10/12/2026 10:15 WIB\n"
        "Barang Qty Harga Jumlah\n"
        "Masker medis 2 Rp12.000 Rp24.000\n"
        "Plester luka 1 Rp13.500 Rp13.500\n"
        "Subtotal Rp37.500\n"
        "TOTAL BAYAR Rp37.500\n"
        "Tunai Rp50.000\n"
        "Kembalian Rp12.500\n"
    )
    res = classify_and_extract(text)
    assert res.document_type == "INVOICE"
    assert res.merchant_name == "APOTEK EMBUN"
    assert res.transaction_date == "10/12/2026"
    assert res.payment_method == "TUNAI"
    assert len(res.items) == 2
    assert "Masker medis" in res.items[0]
    assert res.total_idr == 37500
    assert res.status == "OK"


def test_excel_writer_literal_text_numeric_total_and_no_overwrite(tmp_path: Path):
    records = [
        BatchRecord(
            "=HYPERLINK(\"http://bad\").pdf", "PDF", "PDF_TEXT", "BANK_STATEMENT",
            "Bank Contoh", "April 2026", "", "",
            None, None, 103275.97, 6761071.79, 4763000, 2101347.76, None, None, "OK", "",
        ),
        BatchRecord(
            "photo.jpg", "JPG", "OCR", "PAYMENT_RECEIPT",
            "Toko Contoh", "28 April 2026", "QRIS", "",
            None, -55000, None, None, None, None, None, None, "OK", "",
        ),
        BatchRecord(
            "table.png", "PNG", "OCR", "PAYMENT_TABLE",
            "Kantor Contoh", "April 2026", "", "",
            None, None, None, None, None, None, 4581509, 455000, "OK", "",
        ),
    ]
    out_path = resolve_non_overwriting_output_path(tmp_path, Path("results.xlsx"))
    write_results_workbook(records, out_path)

    # Refuses to overwrite existing workbook
    with pytest.raises(FileExistsError):
        write_results_workbook(records, out_path)

    # Verify with built-in reader
    headers, rows = read_results_workbook(out_path)
    assert tuple(headers) == EXPECTED_HEADERS
    assert len(rows) == 3
    assert rows[0]["filename"] == '=HYPERLINK("http://bad").pdf'
    assert rows[0]["opening_balance_idr"] == 103275.97
    assert rows[0]["total_expense_idr"] == 4763000
    assert rows[1]["merchant_name"] == "Toko Contoh"
    assert rows[1]["payment_method"] == "QRIS"
    assert rows[1]["amount_idr"] == -55000
    assert rows[2]["unpaid_total_idr"] == 4581509
    assert rows[2]["paid_total_idr"] == 455000

    # Verify no <f> formula elements exist in raw worksheet XML
    with zipfile.ZipFile(out_path, "r") as zf:
        xml_text = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
    assert "<f>" not in xml_text and "<f " not in xml_text

    # Verify openpyxl opens it cleanly with matching values
    wb = openpyxl.load_workbook(out_path)
    ws = wb.active
    assert ws.max_row == 4
    assert ws.max_column == 18
    assert ws["K2"].value == 103275.97
    assert ws["N2"].value == 2101347.76
    assert ws["J3"].value == -55000
    assert ws["O4"].value == 4581509
    assert ws["P4"].value == 455000


def test_web_store_json_and_excel_hyperlink_export(tmp_path: Path):
    from services.web_store import (
        compute_spending_summary,
        export_records_to_excel,
        load_records,
        save_records,
    )

    uploads = tmp_path / "data" / "uploads"
    uploads.mkdir(parents=True)
    dummy_img = uploads / "20261210_apotek_embun.jpg"
    dummy_img.write_bytes(b"fake")

    json_path = tmp_path / "data" / "records.json"
    excel_path = tmp_path / "output" / "total_data_invoice.xlsx"

    sample_records = [
        {
            "id": "abc12345",
            "created_at": "2026-12-10 05:45:00",
            "transaction_date": "10/12/2026",
            "merchant_name": "=APOTEK EMBUN",
            "document_type": "INVOICE",
            "payment_method": "TUNAI",
            "items": ["Masker medis (2x, Rp24.000)"],
            "items_summary": "Masker medis (2x, Rp24.000)",
            "total_idr": 64000,
            "amount_idr": None,
            "opening_balance_idr": None,
            "total_income_idr": None,
            "total_expense_idr": None,
            "ending_balance_idr": None,
            "unpaid_total_idr": None,
            "paid_total_idr": None,
            "notes": "",
            "status": "OK",
            "reason": "",
            "filename": dummy_img.name,
            "relative_file_link": f"../data/uploads/{dummy_img.name}",
        },
        {
            "id": "def67890",
            "created_at": "2026-12-10 06:00:00",
            "transaction_date": "10/12/2026",
            "merchant_name": "Toko Sembako",
            "document_type": "PAYMENT_RECEIPT",
            "payment_method": "QRIS",
            "items": [],
            "items_summary": "",
            "total_idr": None,
            "amount_idr": -55000,
            "opening_balance_idr": None,
            "total_income_idr": None,
            "total_expense_idr": None,
            "ending_balance_idr": None,
            "unpaid_total_idr": None,
            "paid_total_idr": None,
            "notes": "",
            "status": "OK",
            "reason": "",
            "filename": "",
            "relative_file_link": "",
        },
        {
            "id": "ghi11111",
            "created_at": "2026-12-10 06:10:00",
            "transaction_date": "10/12/2026",
            "merchant_name": "ISP Internet",
            "document_type": "INVOICE",
            "payment_method": "TRANSFER BANK",
            "items": ["Internet Bulanan (Rp455.000)"],
            "items_summary": "Internet Bulanan (Rp455.000)",
            "total_idr": 455000,
            "amount_idr": None,
            "opening_balance_idr": None,
            "total_income_idr": None,
            "total_expense_idr": None,
            "ending_balance_idr": None,
            "unpaid_total_idr": None,
            "paid_total_idr": None,
            "notes": "",
            "status": "OK",
            "reason": "",
            "filename": "",
            "relative_file_link": "",
        },
    ]
    save_records(sample_records, json_path)
    loaded = load_records(json_path)
    assert len(loaded) == 3

    summary = compute_spending_summary(loaded)
    assert summary["grand_total_idr"] == 574000
    assert summary["by_method"]["TUNAI"]["total_idr"] == 64000
    assert summary["by_method"]["QRIS"]["total_idr"] == 55000
    assert summary["by_method"]["TRANSFER BANK"]["total_idr"] == 455000

    export_records_to_excel(loaded, excel_path, uploads_dir=uploads)
    wb = openpyxl.load_workbook(excel_path)
    assert wb.sheetnames == ["Total Data Invoice", "Ringkasan Dashboard"]

    ws = wb["Total Data Invoice"]
    assert ws.max_row == 4
    assert ws["D2"].value == "'=APOTEK EMBUN"  # Formula-safe literal text
    assert ws["F2"].value == "TUNAI"
    assert ws["H2"].value == 64000  # spend_idr
    assert ws["H3"].value == 55000  # abs(-55000) for QRIS receipt
    assert ws["H4"].value == 455000  # TRANSFER BANK
    assert ws["U2"].value == "Buka File"
    assert ws["U2"].hyperlink is not None
    assert ws["U2"].hyperlink.target == f"../data/uploads/{dummy_img.name}"

    ws_dash = wb["Ringkasan Dashboard"]
    assert ws_dash["A4"].value == "QRIS"
    assert ws_dash["A5"].value == "TUNAI"
    assert ws_dash["A6"].value == "TRANSFER BANK"
    assert ws_dash["A8"].value == "TOTAL KESELURUHAN"
    assert str(ws_dash["C8"].value).startswith("=SUM(")


def test_web_store_upsert_prevents_duplicate_file_hash():
    from services.web_store import compute_bytes_sha256, upsert_record

    h = compute_bytes_sha256(b"same-receipt-bytes")
    rec1 = {"id": "orig0001", "file_hash": h, "merchant_name": "Sop Kaki", "total_idr": 50000}
    rec2 = {"id": "new00002", "file_hash": h, "merchant_name": "Sop Kaki 3 Saudara", "total_idr": 55000}

    records, act1 = upsert_record([], rec1)
    assert act1 == "inserted"
    assert len(records) == 1

    # Submitting the same file again updates the existing row instead of duplicating
    records, act2 = upsert_record(records, rec2, allow_duplicate=False)
    assert act2 == "updated"
    assert len(records) == 1
    assert records[0]["id"] == "orig0001"
    assert records[0]["total_idr"] == 55000

    # Explicit opt-in still allows adding a new row
    records, act3 = upsert_record(records, rec2, allow_duplicate=True)
    assert act3 == "inserted"
    assert len(records) == 2
