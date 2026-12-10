"""Document classification and Indonesian Rupiah invoice total extraction.

Both embedded PDF text and OCR output are routed through these exact same rules.
Document type is determined strictly from text content, never from filename or extension.
"""

from __future__ import annotations

import re
from typing import Optional

from services.models import ClassificationResult, NumericAmount

# Strong signals for invoices, receipts, and payment bills.
INVOICE_STRONG_PATTERNS = (
    re.compile(r"\binvoice\b", re.IGNORECASE),
    re.compile(r"\bfaktur\b", re.IGNORECASE),
    re.compile(r"\bkwitansi\b", re.IGNORECASE),
    re.compile(r"\bkuitansi\b", re.IGNORECASE),
    re.compile(r"\btagihan\b", re.IGNORECASE),
    re.compile(r"\bjumlah\s+tagihan\b", re.IGNORECASE),
    re.compile(r"\btotal\s+tagihan\b", re.IGNORECASE),
    re.compile(r"\bgrand\s+total\b", re.IGNORECASE),
    re.compile(r"\btotal\s+bayar\b", re.IGNORECASE),
    re.compile(r"\btotal\s+pembayaran\b", re.IGNORECASE),
    re.compile(r"\bamount\s+due\b", re.IGNORECASE),
    re.compile(r"\bbalance\s+due\b", re.IGNORECASE),
    re.compile(r"\bstruk\b", re.IGNORECASE),
    re.compile(r"\bnota\s+(?:pembelian|penjualan|pembayaran|tunai|kontan)\b", re.IGNORECASE),
    re.compile(r"\bbukti\s+pembayaran\b", re.IGNORECASE),
    re.compile(r"\bpayment\s+receipt\b", re.IGNORECASE),
    re.compile(r"\bmerchant\b", re.IGNORECASE),
)

INVOICE_SUPPORT_PATTERNS = (
    re.compile(r"\bsubtotal\b", re.IGNORECASE),
    re.compile(r"\bsub\s*-?\s*total\b", re.IGNORECASE),
    re.compile(r"\bppn\b", re.IGNORECASE),
    re.compile(r"\bpajak\b", re.IGNORECASE),
    re.compile(r"\bjatuh\s+tempo\b", re.IGNORECASE),
    re.compile(r"\bdue\s+date\b", re.IGNORECASE),
    re.compile(r"\bqty\b", re.IGNORECASE),
    re.compile(r"\bharga\s+satuan\b", re.IGNORECASE),
    re.compile(r"\bunit\s+price\b", re.IGNORECASE),
    re.compile(r"\bbill\s+to\b", re.IGNORECASE),
    re.compile(r"\bkepada\s*:\s*", re.IGNORECASE),
    re.compile(r"\bno\.?\s*(?:invoice|faktur|nota|transaksi|order|pesanan)\b", re.IGNORECASE),
)

# Signals for payment receipts (e.g. mobile banking / QRIS transaction details).
PAYMENT_RECEIPT_REQUIRED_PATTERNS = (
    re.compile(r"\brincian\s+transaksi\b", re.IGNORECASE),
    re.compile(r"\bid\s+transaksi\b", re.IGNORECASE),
)

# Captures a minus-signed Rupiah amount on outgoing payment receipts (e.g. -Rp55.000 or Rp -55.000).
MINUS_RUP_AMOUNT_REGEX = re.compile(
    r"(?:"
    r"[-−–—]\s*(?:Rp\.?|IDR)\s*(?P<num1>\d(?:[\d.,]*\d)?)(?P<trail1>,-)?"
    r"|"
    r"(?:Rp\.?|IDR)\s*[-−–—]\s*(?P<num2>\d(?:[\d.,]*\d)?)(?P<trail2>,-)?"
    r")",
    re.IGNORECASE,
)

# Signals for routine payment summary tables (with paid/unpaid subtotals).
PAYMENT_TABLE_HEADER_PATTERNS = (
    re.compile(r"\bpembayaran\s+rutin\b", re.IGNORECASE),
    re.compile(r"\bjenis\s+biaya\b", re.IGNORECASE),
)

# Signals that indicate a bank statement rather than an invoice or letter.
BANK_STATEMENT_PATTERNS = (
    re.compile(r"\be-?statement\b", re.IGNORECASE),
    re.compile(r"\brekening\s+koran\b", re.IGNORECASE),
    re.compile(r"\bmutasi\s+rekening\b", re.IGNORECASE),
    re.compile(r"\baccount\s+statement\b", re.IGNORECASE),
    re.compile(r"\bsaldo\s+awal\b", re.IGNORECASE),
    re.compile(r"\bsaldo\s+akhir\b", re.IGNORECASE),
    re.compile(r"\bopening\s+balance\b", re.IGNORECASE),
    re.compile(r"\bclosing\s+balance\b", re.IGNORECASE),
    re.compile(r"\bringkasan\s+(?:rekening|saldo|transaksi)\b", re.IGNORECASE),
    re.compile(r"\bbluaccount\b", re.IGNORECASE),
)

# Signals for formal/informal letters (Indonesian & English).
LETTER_STRONG_PATTERNS = (
    re.compile(r"\bsurat\s+(?:keterangan|edaran|pemberitahuan|permohonan|keputusan|tugas|pernyataan|undangan|kuasa|pengantar|resmi)\b", re.IGNORECASE),
    re.compile(r"\bdengan\s+hormat\b", re.IGNORECASE),
    re.compile(r"\bhormat\s+(?:kami|saya)\b", re.IGNORECASE),
    re.compile(r"\bkepada\s+yth\.?\b", re.IGNORECASE),
    re.compile(r"\byth\.?\s+(?:bapak|ibu|sdr|saudara|pimpinan|kepala)\b", re.IGNORECASE),
    re.compile(r"\bperihal\s*:", re.IGNORECASE),
    re.compile(r"\bnomor\s*:\s*[\w./-]+\b", re.IGNORECASE),
    re.compile(r"\blampiran\s*:", re.IGNORECASE),
    re.compile(r"\bdear\s+[a-z]", re.IGNORECASE),
    re.compile(r"\bsincerely\b", re.IGNORECASE),
    re.compile(r"\bbest\s+regards\b", re.IGNORECASE),
    re.compile(r"\byours\s+(?:faithfully|sincerely|truly)\b", re.IGNORECASE),
)

# Final total labels; explicitly excludes subtotal, tax, discount, fees, or item counts.
FINAL_TOTAL_LABEL_REGEX = re.compile(
    r"(?<!sub)(?<!sub\s)(?<!sub-)"
    r"\b("
    r"grand\s+total|"
    r"total\s+tagihan|"
    r"jumlah\s+tagihan|"
    r"total\s+bayar|"
    r"total\s+pembayaran|"
    r"total\s+akhir|"
    r"total\s+keseluruhan|"
    r"total\s+yang\s+harus\s+dibayar|"
    r"amount\s+due|"
    r"balance\s+due|"
    r"net\s+total|"
    r"total\s+due|"
    r"total\s+amount|"
    r"total"
    r")\b",
    re.IGNORECASE,
)

DISQUALIFYING_LINE_TERMS = re.compile(
    r"\b("
    r"sub\s*-?\s*total|"
    r"subtotal|"
    r"tax|ppn|pph|pajak|vat|"
    r"diskon|discount|potongan|voucher|promo|"
    r"ongkir|ongkos\s+kirim|shipping|delivery|"
    r"admin|biaya\s+layanan|service\s+charge|"
    r"total\s+(?:item|items|qty|quantity|barang|berat|produk|unit|pajak|ppn|diskon|saldo|kredit|debit|pemasukan|pengeluaran|transaksi|mutasi)"
    r")\b",
    re.IGNORECASE,
)

# Captures an optional currency prefix (Rp / IDR) followed by a numeric token.
AMOUNT_TOKEN_REGEX = re.compile(
    r"(?P<prefix>(?:Rp\.?|IDR)\s*)?"
    r"(?P<number>\d(?:[\d.,]*\d)?)"
    r"(?P<trailing>,-)?",
    re.IGNORECASE,
)


def parse_whole_rupiah_token(number_text: str, has_dash_zero: bool = False) -> tuple[Optional[int], str]:
    """Parse an unambiguous whole-rupiah number string into an integer.

    Returns (amount, status_code) where status_code is "OK" or "AMBIGUOUS".
    Never guesses or silently repairs malformed groupings.
    """
    raw = number_text.strip()
    if not raw or not re.fullmatch(r"\d[\d.,]*", raw):
        return (None, "AMBIGUOUS")

    # Plain digits without separators (e.g., "150000")
    if "." not in raw and "," not in raw:
        if len(raw) > 1 and raw.startswith("0"):
            return (None, "AMBIGUOUS")
        return (int(raw), "OK")

    # Both '.' and ',' present: determine whether Indonesian (1.500.000,00) or US (1,500,000.00)
    if "." in raw and "," in raw:
        last_dot = raw.rfind(".")
        last_comma = raw.rfind(",")
        if last_comma > last_dot:
            # Indonesian style: dots are thousands, comma is decimal
            int_part, dec_part = raw.rsplit(",", 1)
            if not re.fullmatch(r"\d{1,3}(?:\.\d{3})+", int_part):
                return (None, "AMBIGUOUS")
            if dec_part in ("0", "00"):
                return (int(int_part.replace(".", "")), "OK")
            return (None, "AMBIGUOUS")
        else:
            # US/International style: commas are thousands, dot is decimal
            int_part, dec_part = raw.rsplit(".", 1)
            if not re.fullmatch(r"\d{1,3}(?:,\d{3})+", int_part):
                return (None, "AMBIGUOUS")
            if dec_part in ("0", "00"):
                return (int(int_part.replace(",", "")), "OK")
            return (None, "AMBIGUOUS")

    # Only '.' present
    if "." in raw:
        if re.fullmatch(r"\d{1,3}(?:\.\d{3})+", raw):
            return (int(raw.replace(".", "")), "OK")
        # Single decimal like "15000.00"
        if re.fullmatch(r"\d+\.00", raw) and not has_dash_zero:
            return (int(raw.split(".")[0]), "OK")
        return (None, "AMBIGUOUS")

    # Only ',' present
    if "," in raw:
        if re.fullmatch(r"\d{1,3}(?:,\d{3})+", raw):
            return (int(raw.replace(",", "")), "OK")
        # Single decimal like "15000,00"
        if re.fullmatch(r"\d+,00", raw) and not has_dash_zero:
            return (int(raw.split(",")[0]), "OK")
        return (None, "AMBIGUOUS")

    return (None, "AMBIGUOUS")


def _extract_amount_from_segment(segment: str) -> tuple[Optional[int], str]:
    """Extract a single unambiguous whole-rupiah amount from text following a total label."""
    # Ignore percentage values like "11%" and normalize stray OCR spaces around thousands dots/commas (e.g. "105. 000").
    cleaned = re.sub(r"\b\d+(?:[.,]\d+)?\s*%", "", segment)
    cleaned = re.sub(r"(?<=\d)\s*([.,])\s*(?=\d{3}\b)", r"\1", cleaned)
    matches = list(AMOUNT_TOKEN_REGEX.finditer(cleaned))
    if not matches:
        return (None, "NONE")

    # Prefer tokens explicitly prefixed with Rp/IDR if multiple numbers appear (e.g., date + amount).
    prefixed = [m for m in matches if m.group("prefix")]
    candidates = prefixed if prefixed else matches

    parsed_values: list[int] = []
    saw_ambiguous = False
    for match in candidates:
        token = match.group("number")
        has_dash = bool(match.group("trailing"))
        val, status = parse_whole_rupiah_token(token, has_dash_zero=has_dash)
        if status == "OK" and val is not None:
            parsed_values.append(val)
        else:
            saw_ambiguous = True

    if not parsed_values:
        return (None, "AMBIGUOUS" if saw_ambiguous else "NONE")

    unique_vals = set(parsed_values)
    if len(unique_vals) == 1:
        return (parsed_values[0], "OK")
    return (None, "AMBIGUOUS")


def extract_invoice_total_idr(text: str) -> tuple[Optional[int], str]:
    """Extract a clearly labelled final invoice total in whole IDR.

    Returns (total_idr, reason) where reason is "" on success, or one of:
    TOTAL_MISSING, TOTAL_AMBIGUOUS, TOTAL_CONFLICT.
    """
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    found_totals: list[tuple[int, int]] = []  # (priority, value); higher priority = more specific label
    saw_ambiguous = False

    for idx, line in enumerate(lines):
        if DISQUALIFYING_LINE_TERMS.search(line):
            continue

        label_matches = list(FINAL_TOTAL_LABEL_REGEX.finditer(line))
        if not label_matches:
            continue

        # Use the last matching label on the line (handles layouts like "Description | Total: Rp 50.000").
        match = label_matches[-1]
        label_text = match.group(1).lower().strip()
        priority = 2 if label_text != "total" else 1

        after_label = line[match.end():].lstrip(" :=\t|-")
        amount, status = _extract_amount_from_segment(after_label)

        # If the label is alone on its line, check the immediate next line for a standalone amount.
        if status == "NONE" and not after_label and idx + 1 < len(lines):
            next_line = lines[idx + 1]
            if not DISQUALIFYING_LINE_TERMS.search(next_line) and not FINAL_TOTAL_LABEL_REGEX.search(next_line):
                if re.fullmatch(r"(?:Rp\.?|IDR)?\s*\d[\d.,]*(?:,-)?", next_line, re.IGNORECASE):
                    amount, status = _extract_amount_from_segment(next_line)

        if status == "OK" and amount is not None:
            found_totals.append((priority, amount))
        elif status == "AMBIGUOUS":
            saw_ambiguous = True

    if not found_totals:
        return (None, "TOTAL_AMBIGUOUS" if saw_ambiguous else "TOTAL_MISSING")

    # If all detected final totals agree on the exact same value, accept it.
    all_values = {val for _, val in found_totals}
    if len(all_values) == 1:
        if saw_ambiguous:
            return (None, "TOTAL_AMBIGUOUS")
        return (next(iter(all_values)), "")

    # If a specific final-total label (e.g. "Grand Total" / "Jumlah Tagihan") exists
    # alongside a generic "Total" label with a different value, that is still contradictory
    # unless only specific labels exist and all agree — treat conflicting totals conservatively.
    return (None, "TOTAL_CONFLICT")


def extract_payment_receipt_amount_idr(text: str) -> tuple[Optional[int], str]:
    """Extract an unambiguous minus-signed whole-rupiah outgoing amount from a payment receipt.

    Returns (signed_negative_amount, reason) where reason is "" on success, or one of:
    AMOUNT_MISSING, AMOUNT_AMBIGUOUS, AMOUNT_CONFLICT.
    """
    matches = list(MINUS_RUP_AMOUNT_REGEX.finditer(text))
    if not matches:
        return (None, "AMOUNT_MISSING")

    parsed_values: list[int] = []
    saw_ambiguous = False
    for match in matches:
        token = match.group("num1") or match.group("num2") or ""
        has_dash = bool(match.group("trail1") or match.group("trail2"))
        val, status = parse_whole_rupiah_token(token, has_dash_zero=has_dash)
        if status == "OK" and val is not None and val > 0:
            parsed_values.append(-val)
        else:
            saw_ambiguous = True

    if not parsed_values:
        return (None, "AMOUNT_AMBIGUOUS" if saw_ambiguous else "AMOUNT_MISSING")

    unique_vals = set(parsed_values)
    if len(unique_vals) == 1:
        if saw_ambiguous:
            return (None, "AMOUNT_AMBIGUOUS")
        return (parsed_values[0], "")

    return (None, "AMOUNT_CONFLICT")


def parse_rupiah_decimal_token(number_text: str) -> tuple[Optional[NumericAmount], str]:
    """Parse an unambiguous Indonesian/international Rupiah amount (integer or 2-decimal).

    Returns int when fractional cents are zero, float (rounded to 2 decimals) otherwise.
    """
    raw = number_text.strip().lstrip("-−–— ").strip()
    if not raw or not re.fullmatch(r"\d[\d.,]*", raw):
        return (None, "AMBIGUOUS")

    # Try whole-rupiah first
    whole_val, whole_status = parse_whole_rupiah_token(raw)
    if whole_status == "OK" and whole_val is not None:
        return (whole_val, "OK")

    # Indonesian decimal: 103.275,97 or 571,79
    if "," in raw:
        int_part, dec_part = raw.rsplit(",", 1)
        if re.fullmatch(r"\d{1,2}", dec_part) and (
            re.fullmatch(r"\d{1,3}(?:\.\d{3})+", int_part) or re.fullmatch(r"\d+", int_part)
        ):
            val = round(float(f"{int_part.replace('.', '')}.{dec_part}"), 2)
            return (int(val) if val.is_integer() else val, "OK")

    # International decimal: 103,275.97 or 571.79
    if "." in raw:
        int_part, dec_part = raw.rsplit(".", 1)
        if re.fullmatch(r"\d{1,2}", dec_part) and (
            re.fullmatch(r"\d{1,3}(?:,\d{3})+", int_part) or re.fullmatch(r"\d+", int_part)
        ):
            val = round(float(f"{int_part.replace(',', '')}.{dec_part}"), 2)
            return (int(val) if val.is_integer() else val, "OK")

    return (None, "AMBIGUOUS")


def extract_bank_statement_summary(text: str) -> tuple[dict[str, Optional[NumericAmount]], str]:
    """Extract opening balance, total income, total expense, and ending balance from visual rows."""
    label_patterns: dict[str, re.Pattern[str]] = {
        "opening_balance_idr": re.compile(r"\b(?:saldo\s+awal|initial\s+balance|opening\s+balance)\b", re.IGNORECASE),
        "total_income_idr": re.compile(r"\b(?:total\s+pemasukan|total\s+income)\b", re.IGNORECASE),
        "total_expense_idr": re.compile(r"\b(?:total\s+pengeluaran|total\s+expense)\b", re.IGNORECASE),
        "ending_balance_idr": re.compile(r"\b(?:saldo\s+akhir|ending\s+balance|closing\s+balance)\b", re.IGNORECASE),
    }
    found: dict[str, list[NumericAmount]] = {k: [] for k in label_patterns}

    for line in (ln.strip() for ln in text.splitlines() if ln.strip()):
        for field, pat in label_patterns.items():
            m = pat.search(line)
            if not m:
                continue
            after = line[m.end():]
            # Look for the amount following this label on the same visual row.
            num_matches = re.findall(r"(?:[-−–—]\s*)?(?:(?:Rp\.?|IDR)\s*)?\d[\d.,]*\d|\b\d+\b", after, re.IGNORECASE)
            # Filter out tiny non-currency numbers when a formatted amount is present; take last token after label.
            parsed_here: list[NumericAmount] = []
            for tok in num_matches:
                clean_tok = re.sub(r"^(?:[-−–—]\s*)?(?:(?:Rp\.?|IDR)\s*)?", "", tok, flags=re.IGNORECASE)
                val, st = parse_rupiah_decimal_token(clean_tok)
                if st == "OK" and val is not None:
                    parsed_here.append(val)
            if len(parsed_here) == 1:
                found[field].append(parsed_here[0])

    result: dict[str, Optional[NumericAmount]] = {}
    for field, vals in found.items():
        if not vals:
            result[field] = None
        elif len(set(vals)) == 1:
            result[field] = vals[0]
        else:
            return ({k: None for k in label_patterns}, "STATEMENT_VALUE_CONFLICT")

    if any(result[k] is None for k in label_patterns):
        return (result, "STATEMENT_SUMMARY_INCOMPLETE")

    opening = float(result["opening_balance_idr"])  # type: ignore[arg-type]
    income = float(result["total_income_idr"])  # type: ignore[arg-type]
    expense = float(result["total_expense_idr"])  # type: ignore[arg-type]
    ending = float(result["ending_balance_idr"])  # type: ignore[arg-type]

    # Verify arithmetic consistency: opening + income - expense == ending (within 0.05 IDR rounding).
    if abs((opening + income - expense) - ending) > 0.05:
        return (result, "STATEMENT_BALANCE_MISMATCH")

    return (result, "")


def extract_payment_table_totals(text: str) -> tuple[Optional[int], Optional[int], str]:
    """Extract Belum Lunas (unpaid) and Lunas (paid) totals from a payment summary table."""
    # Prefer the cleaned TABLE_ROWS block when present.
    section = text.split("--- TABLE_ROWS ---", 1)[1] if "--- TABLE_ROWS ---" in text else text
    lines = [ln.strip() for ln in section.splitlines() if ln.strip()]

    # Narrow to the TOTAL summary block if a TOTAL header line exists.
    # Include 1 line above TOTAL because merged summary cells often center
    # "TOTAL" vertically between the Belum Lunas and Lunas rows.
    total_idx = -1
    for i, ln in enumerate(lines):
        if re.search(r"\btotal\b", ln, re.IGNORECASE):
            total_idx = i
    raw_summary = lines[max(0, total_idx - 1):] if total_idx >= 0 else lines
    # Exclude numbered data rows from the table body (e.g. "8 April Air Minum ...").
    summary_lines = [ln for ln in raw_summary if not re.match(r"^\d+\s+", ln)]

    unpaid_vals: list[int] = []
    paid_vals: list[int] = []

    unpaid_re = re.compile(
        r"\bbelum\s+lunas\b[^0-9\n]{0,30}(?:Rp\.?|IDR)\s*(?P<num>\d(?:[\d.,]*\d)?)(?P<trail>,-)?",
        re.IGNORECASE,
    )
    paid_re = re.compile(
        r"\blunas\b[^0-9\n]{0,30}(?:Rp\.?|IDR)\s*(?P<num>\d(?:[\d.,]*\d)?)(?P<trail>,-)?",
        re.IGNORECASE,
    )
    standalone_rp_re = re.compile(
        r"^(?:Rp\.?|IDR)\s*(?P<num>\d(?:[\d.,]*\d)?)(?P<trail>,-)?$",
        re.IGNORECASE,
    )

    for idx, ln in enumerate(summary_lines):
        if re.search(r"\bbelum\s+lunas\b", ln, re.IGNORECASE):
            matched_unpaid = False
            for m in unpaid_re.finditer(ln):
                val, st = parse_whole_rupiah_token(m.group("num"), has_dash_zero=bool(m.group("trail")))
                if st == "OK" and val is not None:
                    unpaid_vals.append(val)
                    matched_unpaid = True
            if not matched_unpaid and idx + 1 < len(summary_lines):
                nxt = summary_lines[idx + 1]
                if not re.search(r"\blunas\b", nxt, re.IGNORECASE):
                    m_nxt = standalone_rp_re.search(nxt)
                    if m_nxt:
                        val, st = parse_whole_rupiah_token(m_nxt.group("num"), has_dash_zero=bool(m_nxt.group("trail")))
                        if st == "OK" and val is not None:
                            unpaid_vals.append(val)
            continue

        if re.search(r"\blunas\b", ln, re.IGNORECASE) and not re.search(r"[a-zA-Z]{2,}\s+lunas\b", ln, re.IGNORECASE):
            matched_paid = False
            for m in paid_re.finditer(ln):
                val, st = parse_whole_rupiah_token(m.group("num"), has_dash_zero=bool(m.group("trail")))
                if st == "OK" and val is not None:
                    paid_vals.append(val)
                    matched_paid = True
            if not matched_paid and idx + 1 < len(summary_lines):
                nxt = summary_lines[idx + 1]
                if not re.search(r"\blunas\b", nxt, re.IGNORECASE):
                    m_nxt = standalone_rp_re.search(nxt)
                    if m_nxt:
                        val, st = parse_whole_rupiah_token(m_nxt.group("num"), has_dash_zero=bool(m_nxt.group("trail")))
                        if st == "OK" and val is not None:
                            paid_vals.append(val)

    unpaid: Optional[int] = None
    paid: Optional[int] = None

    if len(set(unpaid_vals)) == 1:
        unpaid = unpaid_vals[0]
    elif len(set(unpaid_vals)) > 1:
        return (None, None, "TABLE_TOTAL_CONFLICT")

    if len(set(paid_vals)) == 1:
        paid = paid_vals[0]
    elif len(set(paid_vals)) > 1:
        return (None, None, "TABLE_TOTAL_CONFLICT")

    if unpaid is None or paid is None:
        return (unpaid, paid, "TABLE_TOTAL_MISSING")

    return (unpaid, paid, "")


def detect_document_type(text: str) -> str:
    """Classify document strictly from text content, never from filename or extension."""
    if not text or not any(ch.isalnum() for ch in text):
        return "UNKNOWN"

    # 1. Indonesian transaction detail receipts (Rincian Transaksi + ID Transaksi).
    if all(p.search(text) for p in PAYMENT_RECEIPT_REQUIRED_PATTERNS):
        return "PAYMENT_RECEIPT"

    # 2. Routine payment summary tables (header + Belum Lunas + Lunas).
    has_table_header = any(p.search(text) for p in PAYMENT_TABLE_HEADER_PATTERNS)
    has_unpaid = bool(re.search(r"\bbelum\s+lunas\b", text, re.IGNORECASE))
    has_paid = bool(re.search(r"(?<!belum\s)\blunas\b", text, re.IGNORECASE))
    if has_table_header and has_unpaid and has_paid:
        return "PAYMENT_TABLE"

    invoice_strong = sum(1 for p in INVOICE_STRONG_PATTERNS if p.search(text))
    invoice_support = sum(1 for p in INVOICE_SUPPORT_PATTERNS if p.search(text))
    bank_hits = sum(1 for p in BANK_STATEMENT_PATTERNS if p.search(text))
    letter_hits = sum(1 for p in LETTER_STRONG_PATTERNS if p.search(text))

    # 3. Bank statements with Saldo Awal / Saldo Akhir.
    if bank_hits >= 2 and invoice_strong == 0:
        return "BANK_STATEMENT"

    # 4. Formal invoices / bills.
    if invoice_strong >= 2 or (invoice_strong >= 1 and invoice_support >= 1):
        return "INVOICE"

    # 5. Formal letters.
    if letter_hits >= 2:
        return "LETTER"

    return "UNKNOWN"


def extract_merchant_name(text: str) -> str:
    """Extract the store or merchant name from the top lines of a receipt/document.

    Skips generic headers (e.g. STRUK PEMBELIAN, INVOICE, Rincian Transaksi) and
    status-bar noise (times, percentages). Returns "" when no clear name is found.
    """
    skip_patterns = (
        re.compile(r"^(?:struk|invoice|faktur|kwitansi|kuitansi|nota|rincian\s+transaksi|bukti\s+pembayaran|contoh\s+transaksi|pembayaran\s+rutin)\b", re.IGNORECASE),
        re.compile(r"^(?:no\.?\s*struk|tanggal|date|periode|nama\s*/|rekening\s*/|halaman|page)\b", re.IGNORECASE),
        re.compile(r"^\d{1,2}[:.]\d{2}\b"),  # Mobile status bar clock like "15.21"
        re.compile(r"^[-−–—]?\s*(?:Rp\.?|IDR)\s*\d", re.IGNORECASE),
        re.compile(r"^bluaccount$", re.IGNORECASE),
    )
    lines = [ln.strip(" |_-") for ln in text.splitlines() if ln.strip(" |_-")]
    for line in lines[:8]:
        if len(line) < 3 or len(line) > 70:
            continue
        if not any(ch.isalpha() for ch in line):
            continue
        if any(p.search(line) for p in skip_patterns):
            continue
        # Ignore lines that are mostly symbols/digits (e.g. phone status icons)
        alpha_chars = sum(1 for ch in line if ch.isalpha())
        if alpha_chars < 3:
            continue
        return line
    return ""


MONTH_NAME_PATTERN = (
    r"(?:januari|februari|maret|april|mei|juni|juli|agustus|september|oktober|november|desember|"
    r"january|february|march|may|june|july|august|october|december|"
    r"jan|feb|mar|apr|jun|jul|agu|agt|aug|sep|okt|oct|nov|des|dec)"
)

DATE_PATTERNS = (
    # DD/MM/YYYY or DD-MM-YYYY (optionally with time)
    re.compile(r"\b(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})\b"),
    # YYYY-MM-DD
    re.compile(r"\b(\d{4}-\d{1,2}-\d{1,2})\b"),
    # DD Month YYYY (e.g. 28 April 2026, 03 Apr 2026)
    re.compile(rf"\b(\d{{1,2}}\s+{MONTH_NAME_PATTERN}\s+\d{{4}})\b", re.IGNORECASE),
    # Month YYYY (e.g. Periode April 2026)
    re.compile(rf"\b({MONTH_NAME_PATTERN}\s+\d{{4}})\b", re.IGNORECASE),
)


def extract_transaction_date(text: str) -> str:
    """Extract the most relevant transaction/document date string from text."""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    # Prefer lines explicitly labelled Tanggal / Date / Periode
    for idx, ln in enumerate(lines):
        if re.search(r"\b(?:tanggal|tgl\.?|date|periode|period)\b", ln, re.IGNORECASE):
            for pat in DATE_PATTERNS:
                m = pat.search(ln)
                if m:
                    return m.group(1)
            if idx + 1 < len(lines):
                for pat in DATE_PATTERNS:
                    m = pat.search(lines[idx + 1])
                    if m:
                        return m.group(1)

    for pat in DATE_PATTERNS:
        m = pat.search(text)
        if m:
            return m.group(1)
    return ""


def extract_payment_method(text: str) -> str:
    """Detect payment method (QRIS, TUNAI, TRANSFER BANK) strictly from text."""
    if re.search(r"\b(?:qris|gopay|ovo|dana|shopeepay|linkaja|pan\s+merchant|nama\s+acquirer)\b", text, re.IGNORECASE):
        return "QRIS"
    if re.search(r"\b(?:tuna[iée1l]|cash|ke[mn]balian)\b", text, re.IGNORECASE):
        return "TUNAI"
    if re.search(r"\b(?:transfer|virtual\s+account|m-?banking|internet\s+banking)\b", text, re.IGNORECASE):
        return "TRANSFER BANK"
    return ""


ITEM_HEADER_REGEX = re.compile(
    r"\b(?:barang|item|deskripsi|produk)\b.*\b(?:qty|ary|harga|jumlah|juntah|price)\b",
    re.IGNORECASE,
)

ITEM_STOP_REGEX = re.compile(
    r"\b(?:subtotal|sub\s*-?\s*total|total\s+bayar|grand\s+total|total\s+tagihan|jumlah\s+tagihan|total|tuna[iée1l]|ke[mn]balian|ppn|pajak|diskon|terima\s+kasih)\b",
    re.IGNORECASE,
)

ITEM_LINE_REGEX = re.compile(
    r"^(?P<name>[A-Za-z][A-Za-z0-9\s.,/()_-]{1,45}?)\s+"
    r"(?:(?P<qty>\d{1,3})\s+)?"
    r"(?:[-—]?\s*(?:Rp\.?|IDR)\s*(?P<unit>[\dA-Za-z.,]+)\s*[-—]?\s*)?"
    r"(?:Rp\.?|IDR)\s*(?P<amount>\d[\d.,]*)$",
    re.IGNORECASE,
)


def extract_receipt_items(text: str) -> tuple[str, ...]:
    """Extract purchased line items from receipt text into clean readable strings."""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    items: list[str] = []

    in_items_section = False
    for ln in lines:
        if ITEM_HEADER_REGEX.search(ln):
            in_items_section = True
            continue
        if in_items_section and ITEM_STOP_REGEX.search(ln):
            break
        if ITEM_STOP_REGEX.search(ln):
            continue

        m = ITEM_LINE_REGEX.match(ln)
        if m:
            name = m.group("name").strip(" .|-—")
            if len(name) < 2:
                continue
            qty = m.group("qty")
            amount = m.group("amount")
            if qty:
                items.append(f"{name} ({qty}x, Rp{amount})")
            else:
                items.append(f"{name} (Rp{amount})")
        elif in_items_section and re.search(r"(?:Rp\.?|IDR)", ln, re.IGNORECASE):
            # Preserve item line inside the item table even if unit price had slight OCR noise.
            cleaned = re.sub(r"\s{2,}", " ", ln).strip(" |-—")
            if len(cleaned) >= 4:
                items.append(cleaned)

    return tuple(items)


def classify_and_extract(text: str) -> ClassificationResult:
    """Classify readable text and extract structured amounts and receipt metadata."""
    if not text or not any(ch.isalnum() for ch in text):
        return ClassificationResult(
            document_type="UNKNOWN",
            total_idr=None,
            amount_idr=None,
            status="NEEDS_REVIEW",
            reason="NO_READABLE_TEXT",
        )

    doc_type = detect_document_type(text)
    merchant = extract_merchant_name(text)
    tx_date = extract_transaction_date(text)
    pay_method = extract_payment_method(text)
    items = extract_receipt_items(text) if doc_type == "INVOICE" else ()

    if doc_type == "PAYMENT_RECEIPT":
        amount_idr, reason = extract_payment_receipt_amount_idr(text)
        if amount_idr is not None and not reason:
            return ClassificationResult(
                document_type="PAYMENT_RECEIPT",
                total_idr=None,
                amount_idr=amount_idr,
                merchant_name=merchant,
                transaction_date=tx_date,
                payment_method=pay_method,
                items=(),
                status="OK",
                reason="",
            )
        return ClassificationResult(
            document_type="PAYMENT_RECEIPT",
            total_idr=None,
            amount_idr=None,
            merchant_name=merchant,
            transaction_date=tx_date,
            payment_method=pay_method,
            items=(),
            status="NEEDS_REVIEW",
            reason=reason or "AMOUNT_MISSING",
        )

    if doc_type == "BANK_STATEMENT":
        summary, reason = extract_bank_statement_summary(text)
        return ClassificationResult(
            document_type="BANK_STATEMENT",
            total_idr=None,
            amount_idr=None,
            merchant_name=merchant,
            transaction_date=tx_date,
            payment_method="",
            items=(),
            opening_balance_idr=summary.get("opening_balance_idr"),
            total_income_idr=summary.get("total_income_idr"),
            total_expense_idr=summary.get("total_expense_idr"),
            ending_balance_idr=summary.get("ending_balance_idr"),
            status="OK" if not reason else "NEEDS_REVIEW",
            reason=reason,
        )

    if doc_type == "PAYMENT_TABLE":
        unpaid, paid, reason = extract_payment_table_totals(text)
        return ClassificationResult(
            document_type="PAYMENT_TABLE",
            total_idr=None,
            amount_idr=None,
            merchant_name=merchant,
            transaction_date=tx_date,
            payment_method="",
            items=(),
            unpaid_total_idr=unpaid,
            paid_total_idr=paid,
            status="OK" if not reason else "NEEDS_REVIEW",
            reason=reason,
        )

    if doc_type == "INVOICE":
        total_idr, reason = extract_invoice_total_idr(text)
        if total_idr is not None and not reason:
            return ClassificationResult(
                document_type="INVOICE",
                total_idr=total_idr,
                amount_idr=None,
                merchant_name=merchant,
                transaction_date=tx_date,
                payment_method=pay_method,
                items=items,
                status="OK",
                reason="",
            )
        return ClassificationResult(
            document_type="INVOICE",
            total_idr=None,
            amount_idr=None,
            merchant_name=merchant,
            transaction_date=tx_date,
            payment_method=pay_method,
            items=items,
            status="NEEDS_REVIEW",
            reason=reason or "TOTAL_MISSING",
        )

    if doc_type == "LETTER":
        return ClassificationResult(
            document_type="LETTER",
            total_idr=None,
            amount_idr=None,
            merchant_name=merchant,
            transaction_date=tx_date,
            payment_method="",
            items=(),
            status="OK",
            reason="",
        )

    return ClassificationResult(
        document_type="UNKNOWN",
        total_idr=None,
        amount_idr=None,
        merchant_name=merchant,
        transaction_date=tx_date,
        payment_method=pay_method,
        items=(),
        status="NEEDS_REVIEW",
        reason="DOCUMENT_TYPE_UNKNOWN",
    )
