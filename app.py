"""Total Invoice Reader — Local Offline Web App (Streamlit).

Upload receipt/invoice/statement images or PDFs, review and edit real-world
fields (merchant, date, payment method, items, total), save to JSON, and
automatically export to Excel (.xlsx) with clickable links to archived files.
"""

from __future__ import annotations

import json
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any, Optional

import pandas as pd
import streamlit as st

from services.ocr_engine import check_ocr_availability
from services.web_store import (
    SUPPORTED_WEB_EXTENSIONS,
    analyze_uploaded_file,
    compute_bytes_sha256,
    compute_spending_summary,
    effective_spend_idr,
    export_records_to_excel,
    load_records,
    save_records,
    save_uploaded_bytes,
    upsert_record,
)

PROJECT_ROOT = Path(__file__).resolve().parent
UPLOADS_DIR = PROJECT_ROOT / "data" / "uploads"
RECORDS_JSON_PATH = PROJECT_ROOT / "data" / "records.json"
EXCEL_OUTPUT_PATH = PROJECT_ROOT / "output" / "total_data_invoice.xlsx"
TEMP_DIR = PROJECT_ROOT / ".tmp_ocr"

DOC_TYPES = (
    "INVOICE",
    "PAYMENT_RECEIPT",
    "BANK_STATEMENT",
    "PAYMENT_TABLE",
    "LETTER",
    "UNKNOWN",
)
PAYMENT_METHODS = ("", "QRIS", "TUNAI", "TRANSFER BANK", "LAINNYA")
STATUS_OPTIONS = ("OK", "NEEDS_REVIEW", "ERROR")


def _parse_optional_number(raw: str) -> Optional[float | int]:
    """Parse an optional numeric text input into int, float, or None."""
    cleaned = raw.strip().replace(",", "")
    if not cleaned:
        return None
    val = float(cleaned)
    return int(val) if val.is_integer() else round(val, 2)


def _format_optional_number(val: Any) -> str:
    if val is None or val == "":
        return ""
    return str(val)


def _format_idr(amount: float | int) -> str:
    """Format Rupiah number cleanly for dashboard KPI cards."""
    if isinstance(amount, int) or float(amount).is_integer():
        return f"Rp {int(amount):,}".replace(",", ".")
    return f"Rp {amount:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def main() -> None:
    st.set_page_config(
        page_title="Total Invoice Reader",
        page_icon="🧾",
        layout="wide",
    )

    # Hide Streamlit's overlapping "Press Enter to submit form" hint inside text inputs.
    st.markdown(
        "<style>div[data-testid='InputInstructions'] { display: none !important; }</style>",
        unsafe_allow_html=True,
    )

    st.title("🧾 Total Invoice Reader")
    st.caption(
        "Ekstrak tempat/toko, tanggal, metode pembayaran (Tunai/QRIS/Transfer), daftar barang, dan total uang "
        "secara lokal (offline), edit sebelum simpan, lalu otomatis ekspor ke JSON & Excel (.xlsx)."
    )

    ocr_avail = check_ocr_availability()
    with st.sidebar:
        st.header("Status Sistem Lokal")
        if ocr_avail.available:
            st.success(f"OCR Siap ({ocr_avail.preferred_lang})")
            st.caption(f"{ocr_avail.version}")
        else:
            st.warning(f"OCR Belum Siap ({ocr_avail.reason})")
            st.caption("PDF teks tetap bisa dibaca; gambar membutuhkan Tesseract OCR.")

        st.divider()
        st.subheader("Lokasi Penyimpanan")
        st.code(
            "Arsip File : data/uploads/\n"
            "Data JSON  : data/records.json\n"
            "File Excel : output/total_data_invoice.xlsx",
            language="text",
        )
        st.info(
            "100% Lokal & Offline (tanpa API key).\n\n"
            "File pribadi di `data/uploads/`, `data/records.json`, dan `output/` "
            "otomatis diabaikan oleh `.gitignore` agar aman saat push kode ke GitHub."
        )

    tab_scan, tab_data, tab_dash = st.tabs([
        "1. Upload & Review Dokumen",
        "2. Data Tersimpan & Excel",
        "3. Dashboard Pembelanjaan",
    ])

    # ------------------------------------------------------------------
    # TAB 1: Upload, scan offline, preview, edit, and save
    # ------------------------------------------------------------------
    with tab_scan:
        uploaded = st.file_uploader(
            "Pilih gambar struk / dokumen (JPG, PNG, WEBP, BMP, TIFF, atau PDF)",
            type=[ext.lstrip(".") for ext in SUPPORTED_WEB_EXTENSIONS],
        )

        if uploaded is not None:
            raw_bytes = uploaded.getvalue()
            file_hash = compute_bytes_sha256(raw_bytes)
            file_key = f"{uploaded.name}:{file_hash}"
            if st.session_state.get("last_file_key") != file_key:
                saved_path = save_uploaded_bytes(uploaded.name, raw_bytes, UPLOADS_DIR)
                with st.spinner("Membaca dokumen secara lokal (offline)..."):
                    draft = analyze_uploaded_file(
                        file_path=saved_path,
                        ocr_availability=ocr_avail,
                        temp_root=TEMP_DIR,
                    )
                draft["original_filename"] = uploaded.name
                draft["file_hash"] = file_hash
                draft["relative_file_link"] = f"../data/uploads/{saved_path.name}"
                st.session_state["last_file_key"] = file_key
                st.session_state["current_draft"] = draft

        draft: Optional[dict[str, Any]] = st.session_state.get("current_draft")
        if draft is not None:
            existing_records = load_records(RECORDS_JSON_PATH)
            duplicate_match = next(
                (r for r in existing_records if draft.get("file_hash") and r.get("file_hash") == draft.get("file_hash")),
                None,
            )
            if duplicate_match is not None:
                st.warning(
                    f"File yang sama sudah pernah disimpan (ID `{duplicate_match.get('id')}` — "
                    f"`{duplicate_match.get('merchant_name') or duplicate_match.get('filename')}`). "
                    "Menekan Simpan akan **memperbarui data lama** (tidak membuat baris duplikat), "
                    "kecuali kamu mencentang opsi simpan sebagai baris baru."
                )

            col_preview, col_form = st.columns([1, 1.35], gap="large")

            with col_preview:
                st.subheader("Preview Dokumen")
                saved_path = Path(draft["saved_path"])
                if draft["format"] != "PDF" and saved_path.exists():
                    st.image(str(saved_path), caption=draft["original_filename"], use_container_width=True)
                else:
                    st.info(f"File PDF tersimpan di arsip: `{saved_path.name}`")
                st.caption(f"Metode baca: `{draft['read_method']}` | Format: `{draft['format']}`")

            with col_form:
                st.subheader("Review & Edit Data Struk")
                with st.form("review_form", enter_to_submit=False):
                    doc_type_idx = DOC_TYPES.index(draft["document_type"]) if draft["document_type"] in DOC_TYPES else DOC_TYPES.index("UNKNOWN")
                    pay_val = draft.get("payment_method", "")
                    pay_idx = PAYMENT_METHODS.index(pay_val) if pay_val in PAYMENT_METHODS else 0
                    status_idx = STATUS_OPTIONS.index(draft["status"]) if draft["status"] in STATUS_OPTIONS else 1

                    # --- 5 Data Utama (Real-World Fields) ---
                    c_top1, c_top2 = st.columns(2)
                    with c_top1:
                        merchant_name = st.text_input(
                            "Tempat / Nama Toko",
                            value=draft.get("merchant_name", ""),
                            placeholder="Contoh: APOTEK EMBUN",
                        )
                        payment_method = st.selectbox("Metode Pembayaran", PAYMENT_METHODS, index=pay_idx)
                    with c_top2:
                        transaction_date = st.text_input(
                            "Tanggal Transaksi",
                            value=draft.get("transaction_date", ""),
                            placeholder="Contoh: 10/12/2026",
                        )
                        total_idr_str = st.text_input(
                            "Total Uang (IDR)",
                            value=_format_optional_number(draft.get("total_idr")),
                            placeholder="Contoh: 64000",
                        )

                    items_default = "\n".join(draft.get("items", [])) if draft.get("items") else draft.get("items_summary", "")
                    items_text = st.text_area(
                        "Isi Barang (1 barang per baris)",
                        value=items_default,
                        height=115,
                        placeholder="Contoh:\nMasker medis (2x, Rp24.000)\nPlester luka (1x, Rp13.500)",
                    )

                    # 2 wider columns so PAYMENT_RECEIPT / BANK_STATEMENT labels never truncate.
                    c_meta1, c_meta2 = st.columns(2)
                    with c_meta1:
                        doc_type = st.selectbox("Jenis Dokumen", DOC_TYPES, index=doc_type_idx)
                    with c_meta2:
                        status = st.selectbox("Status", STATUS_OPTIONS, index=status_idx)

                    notes = st.text_input(
                        "Catatan (opsional)",
                        value=draft.get("notes", ""),
                        placeholder="Contoh: Nota tulisan tangan / pembelian kebutuhan kantor",
                    )

                    # --- Detail Tambahan (Bukti QRIS / Rekening Koran / Tabel Pembayaran) ---
                    has_extra = any(
                        draft.get(k) is not None
                        for k in (
                            "amount_idr",
                            "opening_balance_idr",
                            "total_income_idr",
                            "total_expense_idr",
                            "ending_balance_idr",
                            "unpaid_total_idr",
                            "paid_total_idr",
                        )
                    )
                    with st.expander("Detail Tambahan (Bukti Transfer / Rekening Koran / Tabel)", expanded=has_extra):
                        e1, e2 = st.columns(2)
                        with e1:
                            amount_idr_str = st.text_input("amount_idr (Bukti Transfer/QRIS)", value=_format_optional_number(draft.get("amount_idr")))
                            opening_str = st.text_input("opening_balance_idr (Saldo Awal)", value=_format_optional_number(draft.get("opening_balance_idr")))
                            expense_str = st.text_input("total_expense_idr (Pengeluaran)", value=_format_optional_number(draft.get("total_expense_idr")))
                            unpaid_str = st.text_input("unpaid_total_idr (Belum Lunas)", value=_format_optional_number(draft.get("unpaid_total_idr")))
                        with e2:
                            reason = st.text_input("Reason / Keterangan Sistem", value=draft.get("reason", ""))
                            income_str = st.text_input("total_income_idr (Pemasukan)", value=_format_optional_number(draft.get("total_income_idr")))
                            ending_str = st.text_input("ending_balance_idr (Saldo Akhir)", value=_format_optional_number(draft.get("ending_balance_idr")))
                            paid_str = st.text_input("paid_total_idr (Lunas)", value=_format_optional_number(draft.get("paid_total_idr")))

                    allow_dup = False
                    if duplicate_match is not None:
                        allow_dup = st.checkbox("Simpan sebagai baris baru (izinkan duplikat)", value=False)

                    btn_label = (
                        "Perbarui Data yang Ada di JSON & Excel"
                        if (duplicate_match is not None and not allow_dup)
                        else "Simpan ke JSON & Otomatis Update Excel"
                    )
                    submitted = st.form_submit_button(btn_label, type="primary")

                if submitted:
                    try:
                        parsed_items = [ln.strip() for ln in items_text.splitlines() if ln.strip()]
                        new_record = {
                            "id": uuid.uuid4().hex[:8],
                            "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "transaction_date": transaction_date.strip(),
                            "merchant_name": merchant_name.strip(),
                            "document_type": doc_type,
                            "payment_method": payment_method,
                            "items": parsed_items,
                            "items_summary": "; ".join(parsed_items),
                            "total_idr": _parse_optional_number(total_idr_str),
                            "amount_idr": _parse_optional_number(amount_idr_str),
                            "opening_balance_idr": _parse_optional_number(opening_str),
                            "total_income_idr": _parse_optional_number(income_str),
                            "total_expense_idr": _parse_optional_number(expense_str),
                            "ending_balance_idr": _parse_optional_number(ending_str),
                            "unpaid_total_idr": _parse_optional_number(unpaid_str),
                            "paid_total_idr": _parse_optional_number(paid_str),
                            "notes": notes.strip(),
                            "status": status,
                            "reason": reason.strip(),
                            "filename": Path(draft["saved_path"]).name,
                            "file_hash": draft.get("file_hash", ""),
                            "format": draft["format"],
                            "read_method": draft["read_method"],
                            "relative_file_link": draft["relative_file_link"],
                        }
                    except ValueError:
                        st.error("Format angka tidak valid. Gunakan angka murni (misal 64000 atau -55000).")
                    else:
                        records = load_records(RECORDS_JSON_PATH)
                        updated_records, action = upsert_record(
                            records,
                            new_record,
                            allow_duplicate=allow_dup,
                        )
                        save_records(updated_records, RECORDS_JSON_PATH)
                        export_records_to_excel(updated_records, EXCEL_OUTPUT_PATH, uploads_dir=UPLOADS_DIR)
                        if action == "updated":
                            st.success(
                                f"Data diperbarui (tanpa duplikat)! JSON & Excel (`{EXCEL_OUTPUT_PATH.name}`) "
                                "sudah sinkron."
                            )
                        else:
                            st.success(
                                f"Tersimpan! JSON & Excel (`{EXCEL_OUTPUT_PATH.name}`) otomatis diperbarui "
                                f"dengan link ke `{new_record['filename']}`."
                            )

                with st.expander("Lihat Data Mentah (JSON Preview)"):
                    preview_json = {
                        k: v for k, v in draft.items()
                        if k != "saved_path" and v is not None and v != "" and v != []
                    }
                    st.json(preview_json)

    # ------------------------------------------------------------------
    # TAB 2: Saved records table, download Excel/JSON, delete record
    # ------------------------------------------------------------------
    with tab_data:
        records = load_records(RECORDS_JSON_PATH)
        st.subheader(f"Rekap Data Tersimpan ({len(records)} dokumen)")

        if not records:
            st.info("Belum ada data tersimpan. Upload dan simpan dokumen pertama di Tab 1.")
        else:
            df = pd.DataFrame(records)
            display_cols = [
                c for c in (
                    "id", "transaction_date", "merchant_name", "document_type",
                    "payment_method", "items_summary", "total_idr", "amount_idr",
                    "unpaid_total_idr", "paid_total_idr", "notes", "status",
                )
                if c in df.columns
            ]
            st.dataframe(df[display_cols], use_container_width=True, hide_index=True)

            export_records_to_excel(records, EXCEL_OUTPUT_PATH, uploads_dir=UPLOADS_DIR)

            d1, d2 = st.columns(2)
            with d1:
                st.download_button(
                    label="⬇️ Download Excel (total_data_invoice.xlsx)",
                    data=EXCEL_OUTPUT_PATH.read_bytes(),
                    file_name="total_data_invoice.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            with d2:
                st.download_button(
                    label="⬇️ Download JSON (records.json)",
                    data=json.dumps(records, indent=2, ensure_ascii=False).encode("utf-8"),
                    file_name="records.json",
                    mime="application/json",
                )

            st.divider()
            ids = [r["id"] for r in records if "id" in r]
            del_id = st.selectbox("Hapus 1 baris data (opsional)", options=[""] + ids)
            if del_id and st.button("Hapus Baris Terpilih"):
                updated = [r for r in records if r.get("id") != del_id]
                save_records(updated, RECORDS_JSON_PATH)
                export_records_to_excel(updated, EXCEL_OUTPUT_PATH, uploads_dir=UPLOADS_DIR)
                st.success(f"Baris `{del_id}` dihapus dan Excel diperbarui.")
                st.rerun()

    # ------------------------------------------------------------------
    # TAB 3: Dashboard Pembelanjaan (menghitung dari seluruh data terekam)
    # ------------------------------------------------------------------
    with tab_dash:
        records = load_records(RECORDS_JSON_PATH)
        st.subheader("Dashboard Total Pembelanjaan")
        if not records:
            st.info("Belum ada data terekam. Simpan minimal 1 transaksi di Tab 1 untuk melihat dashboard.")
        else:
            summary = compute_spending_summary(records)
            by_method = summary["by_method"]
            grand_total = summary["grand_total_idr"]

            k1, k2, k3, k4 = st.columns(4)
            with k1:
                st.metric(
                    "Total Keseluruhan",
                    _format_idr(grand_total),
                    f"{summary['counted_transactions']} transaksi",
                )
            with k2:
                st.metric(
                    "QRIS",
                    _format_idr(by_method["QRIS"]["total_idr"]),
                    f"{by_method['QRIS']['count']} transaksi",
                )
            with k3:
                st.metric(
                    "TUNAI",
                    _format_idr(by_method["TUNAI"]["total_idr"]),
                    f"{by_method['TUNAI']['count']} transaksi",
                )
            with k4:
                st.metric(
                    "TRANSFER BANK",
                    _format_idr(by_method["TRANSFER BANK"]["total_idr"]),
                    f"{by_method['TRANSFER BANK']['count']} transaksi",
                )

            st.divider()

            method_rows = []
            for method_name, info in by_method.items():
                pct = (info["total_idr"] / grand_total * 100.0) if grand_total > 0 else 0.0
                method_rows.append({
                    "Metode Pembayaran": method_name,
                    "Jumlah Transaksi": info["count"],
                    "Total Pembelanjaan (IDR)": info["total_idr"],
                    "Persentase (%)": round(pct, 1),
                })
            df_method = pd.DataFrame(method_rows)

            c_chart1, c_chart2 = st.columns(2, gap="large")
            with c_chart1:
                st.markdown("**Total Pembelanjaan per Metode Pembayaran**")
                st.bar_chart(df_method.set_index("Metode Pembayaran")["Total Pembelanjaan (IDR)"])

            with c_chart2:
                st.markdown("**Total Pembelanjaan per Tempat / Toko**")
                merchant_totals: dict[str, float] = {}
                for rec in records:
                    spend = effective_spend_idr(rec)
                    if spend is None:
                        continue
                    place = (rec.get("merchant_name") or "").strip() or "(Tanpa Nama Toko)"
                    merchant_totals[place] = merchant_totals.get(place, 0.0) + float(spend)
                if merchant_totals:
                    df_merchant = pd.DataFrame(
                        [{"Tempat / Toko": k, "Total (IDR)": v} for k, v in sorted(merchant_totals.items(), key=lambda x: x[1], reverse=True)]
                    )
                    st.bar_chart(df_merchant.set_index("Tempat / Toko")["Total (IDR)"])
                else:
                    st.caption("Belum ada nominal transaksi untuk ditampilkan.")

            st.markdown("**Tabel Rekap Metode Pembayaran** *(juga tersedia di Sheet `Ringkasan Dashboard` pada Excel)*")
            st.dataframe(df_method, use_container_width=True, hide_index=True)


if __name__ == "__main__":
    main()
