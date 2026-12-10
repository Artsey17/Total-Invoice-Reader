"""Pure-Python OOXML (.xlsx) writer and reader for batch results.

Uses only the Python standard library (zipfile + xml.etree.ElementTree):
- Stores all text cells as inline strings (never evaluated as formulas).
- Stores total_idr as an integer numeric cell when present, or blank otherwise.
- Never silently overwrites an existing workbook.
"""

from __future__ import annotations

import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any, Optional
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

from services.models import BatchRecord, NumericAmount

EXPECTED_HEADERS = (
    "filename",
    "format",
    "read_method",
    "document_type",
    "merchant_name",
    "transaction_date",
    "payment_method",
    "items_summary",
    "total_idr",
    "amount_idr",
    "opening_balance_idr",
    "total_income_idr",
    "total_expense_idr",
    "ending_balance_idr",
    "unpaid_total_idr",
    "paid_total_idr",
    "status",
    "reason",
)

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

CONTENT_TYPES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>
"""

RELS_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"""

WORKBOOK_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Results" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>
"""

WORKBOOK_RELS_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
"""

# Style 0: default text, Style 1: bold header, Style 2: integer (#,##0), Style 3: decimal (#,##0.00).
STYLES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><name val="Calibri"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="1">
    <border><left/><right/><top/><bottom/><diagonal/></border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="4">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>
"""


def _col_letter(col_index: int) -> str:
    """Convert 1-based column index to Excel column letter (1 -> A)."""
    result = ""
    while col_index > 0:
        col_index, remainder = divmod(col_index - 1, 26)
        result = chr(65 + remainder) + result
    return result


def _sanitize_xml_text(value: str) -> str:
    """Strip XML 1.0 illegal control characters while preserving literal text."""
    return "".join(
        ch for ch in value
        if ch in ("\t", "\n", "\r") or (0x20 <= ord(ch) <= 0xD7FF) or (0xE000 <= ord(ch) <= 0xFFFD)
    )


def _inline_str_cell(cell_ref: str, text: str, style_id: int = 0) -> str:
    """Build an inline-string cell guaranteed to be treated as literal text, not a formula."""
    safe = escape(_sanitize_xml_text(text))
    return (
        f'<c r="{cell_ref}" t="inlineStr" s="{style_id}">'
        f'<is><t xml:space="preserve">{safe}</t></is>'
        f"</c>"
    )


def _numeric_cell(cell_ref: str, value: NumericAmount) -> str:
    """Build a numeric cell for integer or 2-decimal Rupiah values."""
    if isinstance(value, int):
        return f'<c r="{cell_ref}" s="2"><v>{value}</v></c>'
    return f'<c r="{cell_ref}" s="3"><v>{value:.2f}</v></c>'


def _build_sheet_xml(records: list[BatchRecord]) -> str:
    """Serialize header and batch records into xl/worksheets/sheet1.xml."""
    rows_xml: list[str] = []

    # Header row (row 1)
    header_cells = [
        _inline_str_cell(f"{_col_letter(idx)}1", name, style_id=1)
        for idx, name in enumerate(EXPECTED_HEADERS, start=1)
    ]
    rows_xml.append(f'<row r="1">{"".join(header_cells)}</row>')

    # Data rows (rows 2..N)
    for row_num, rec in enumerate(records, start=2):
        cells: list[str] = [
            _inline_str_cell(f"A{row_num}", rec.filename),
            _inline_str_cell(f"B{row_num}", rec.format),
            _inline_str_cell(f"C{row_num}", rec.read_method),
            _inline_str_cell(f"D{row_num}", rec.document_type),
            _inline_str_cell(f"E{row_num}", rec.merchant_name),
            _inline_str_cell(f"F{row_num}", rec.transaction_date),
            _inline_str_cell(f"G{row_num}", rec.payment_method),
            _inline_str_cell(f"H{row_num}", rec.items_summary),
        ]
        numeric_fields = (
            ("I", rec.total_idr),
            ("J", rec.amount_idr),
            ("K", rec.opening_balance_idr),
            ("L", rec.total_income_idr),
            ("M", rec.total_expense_idr),
            ("N", rec.ending_balance_idr),
            ("O", rec.unpaid_total_idr),
            ("P", rec.paid_total_idr),
        )
        for col, val in numeric_fields:
            if val is not None:
                cells.append(_numeric_cell(f"{col}{row_num}", val))
        cells.append(_inline_str_cell(f"Q{row_num}", rec.status))
        cells.append(_inline_str_cell(f"R{row_num}", rec.reason))
        rows_xml.append(f'<row r="{row_num}">{"".join(cells)}</row>')

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{NS_MAIN}">'
        "<cols>"
        '<col min="1" max="1" width="38" customWidth="1"/>'
        '<col min="2" max="4" width="18" customWidth="1"/>'
        '<col min="5" max="7" width="22" customWidth="1"/>'
        '<col min="8" max="8" width="42" customWidth="1"/>'
        '<col min="9" max="16" width="20" customWidth="1"/>'
        '<col min="17" max="17" width="16" customWidth="1"/>'
        '<col min="18" max="18" width="32" customWidth="1"/>'
        "</cols>"
        f"<sheetData>{''.join(rows_xml)}</sheetData>"
        "</worksheet>"
    )


def resolve_non_overwriting_output_path(
    output_dir: Path,
    explicit_output: Optional[Path] = None,
) -> Path:
    """Return a target .xlsx path under output_dir, refusing to overwrite existing files."""
    output_dir.mkdir(parents=True, exist_ok=True)

    if explicit_output is not None:
        target = explicit_output if explicit_output.is_absolute() else (output_dir / explicit_output)
        if target.suffix.lower() != ".xlsx":
            raise ValueError("Output file must have a .xlsx extension.")
        if target.exists():
            raise FileExistsError(
                f"Output workbook already exists and will not be overwritten: {target}"
            )
        target.parent.mkdir(parents=True, exist_ok=True)
        return target

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base = output_dir / f"total_data_invoice_results_{stamp}.xlsx"
    if not base.exists():
        return base

    for counter in range(1, 1000):
        candidate = output_dir / f"total_data_invoice_results_{stamp}_{counter:03d}.xlsx"
        if not candidate.exists():
            return candidate
    raise FileExistsError("Unable to allocate a unique output workbook filename.")


def write_results_workbook(records: list[BatchRecord], output_path: Path) -> Path:
    """Write batch records to a new .xlsx workbook without overwriting existing files."""
    if output_path.suffix.lower() != ".xlsx":
        raise ValueError("Output workbook path must end with .xlsx")
    if output_path.exists():
        raise FileExistsError(
            f"Output workbook already exists and will not be overwritten: {output_path}"
        )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    sheet_xml = _build_sheet_xml(records)

    with zipfile.ZipFile(output_path, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES_XML)
        zf.writestr("_rels/.rels", RELS_XML)
        zf.writestr("xl/workbook.xml", WORKBOOK_XML)
        zf.writestr("xl/_rels/workbook.xml.rels", WORKBOOK_RELS_XML)
        zf.writestr("xl/styles.xml", STYLES_XML)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)

    return output_path


def _col_index_from_ref(cell_ref: str) -> int:
    """Convert cell ref like 'E2' to 0-based column index (4)."""
    letters = "".join(ch for ch in cell_ref if ch.isalpha()).upper()
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def read_results_workbook(workbook_path: Path) -> tuple[list[str], list[dict[str, Any]]]:
    """Reopen a written .xlsx workbook and return (headers, rows) with typed values."""
    with zipfile.ZipFile(workbook_path, mode="r") as zf:
        sheet_bytes = zf.read("xl/worksheets/sheet1.xml")

    root = ET.fromstring(sheet_bytes)
    ns = {"m": NS_MAIN}
    sheet_data = root.find("m:sheetData", ns)
    if sheet_data is None:
        return ([], [])

    parsed_rows: list[list[Any]] = []
    for row_el in sheet_data.findall("m:row", ns):
        row_values: dict[int, Any] = {}
        max_col = -1
        for cell_el in row_el.findall("m:c", ns):
            ref = cell_el.attrib.get("r", "")
            col_idx = _col_index_from_ref(ref)
            max_col = max(max_col, col_idx)
            cell_type = cell_el.attrib.get("t")

            if cell_type == "inlineStr":
                text_el = cell_el.find("m:is/m:t", ns)
                row_values[col_idx] = text_el.text if (text_el is not None and text_el.text is not None) else ""
            else:
                val_el = cell_el.find("m:v", ns)
                if val_el is not None and val_el.text is not None:
                    raw_num = val_el.text.strip()
                    row_values[col_idx] = int(raw_num) if raw_num.lstrip("-").isdigit() else float(raw_num)
                else:
                    row_values[col_idx] = None

        width = max(len(EXPECTED_HEADERS), max_col + 1)
        parsed_rows.append([row_values.get(i) for i in range(width)])

    if not parsed_rows:
        return ([], [])

    headers = [str(v) if v is not None else "" for v in parsed_rows[0][: len(EXPECTED_HEADERS)]]
    data_rows: list[dict[str, Any]] = []
    for raw_row in parsed_rows[1:]:
        record = {
            headers[i]: raw_row[i] if i < len(raw_row) else None
            for i in range(len(headers))
        }
        data_rows.append(record)

    return (headers, data_rows)
