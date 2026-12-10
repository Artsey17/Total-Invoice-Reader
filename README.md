# Total Invoice Reader

Aplikasi **pakai pemrosesan lokal & offline** (Windows Python CLI + Web App **Streamlit**) untuk membaca struk pembelian, invoice, bukti transfer/QRIS, rekening koran, surat, dan tabel pembayaran tanpa GPU, tanpa LLM/API key, dan tanpa layanan cloud.

## Tampilan Aplikasi (Screenshots)

### 1. Upload & Review Dokumen (OCR Lokal Offline)
Pengguna cukup mengunggah gambar struk/PDF (`JPG`, `PNG`, `WEBP`, `BMP`, `TIFF`, atau `PDF`). Sidebar kiri otomatis memastikan mesin Tesseract OCR lokal siap bekerja secara offline.

![Tab 1 - Upload & Review Dokumen](assets/screenshots/01_upload_review.png)

### 2. Rekap Data Tersimpan & Ekspor Excel / JSON
Seluruh transaksi yang sudah dicek tersimpan di `data/records.json` dan bisa langsung diunduh sebagai Excel 2-sheet (`total_data_invoice.xlsx` dengan link `Buka File`) maupun JSON.

![Tab 2 - Data Tersimpan & Excel](assets/screenshots/02_data_excel.jpg)

### 3. Dashboard Total Pembelanjaan
Menghitung otomatis total pembelanjaan keseluruhan, rincian per metode pembayaran (**QRIS**, **TUNAI**, **TRANSFER BANK**), serta grafik perbandingan per metode dan per toko.

![Tab 3 - Dashboard Pembelanjaan](assets/screenshots/03_dashboard_pembelanjaan.jpg)

![Tab 3 - Grafik & Tabel Rekap Metode Pembayaran](assets/screenshots/04_dashboard_charts_rekap.png)

## Fitur Utama
- **Offline CPU OCR & PDF Reader:** Membaca teks PDF berbasis koordinat (`pymupdf`), merender halaman PDF scan ke 300 DPI + OCR lokal (`Tesseract`), dan membersihkan gambar tabel berwarna (`Pillow` + Tesseract TSV).
- **Ekstraksi Data Dunia Nyata:** Mendeteksi otomatis **Nama Toko (`merchant_name`)**, **Tanggal (`transaction_date`)**, **Metode Pembayaran (`QRIS`, `TUNAI`, `TRANSFER BANK`, `LAINNYA`)**, **Isi Barang (`items`)**, dan **Total Uang (`total_idr` / `spend_idr`)**.
- **Web App Interaktif (`app.py`):**
  1. **Upload & Review:** Preview dokumen di kiri, edit data di kanan, proteksi anti-duplikat berbasis SHA-256 (`upsert_record`), dan preview JSON.
  2. **Data Tersimpan & Excel:** Rekap tabel, hapus baris, download JSON (`data/records.json`), dan ekspor otomatis ke **Excel 2 Sheet** (`Total Data Invoice` + `Ringkasan Dashboard` berumus `COUNTIF`/`SUMIF`/`SUM`) lengkap dengan hyperlink `Buka File`.
  3. **Dashboard Pembelanjaan:** KPI total keseluruhan dan per metode pembayaran (`QRIS`, `TUNAI`, `TRANSFER BANK`), grafik batang per metode & per toko, serta tabel persentase.
- **Privasi Terjaga:** Semua dokumen pribadi, hasil upload, `records.json`, dan output Excel otomatis diblokir oleh `.gitignore` sehingga hanya kode & 3 file contoh buatan yang masuk GitHub.

## Struktur Proyek

```text
Total Invoice Reader/
├── app.py                        # Web App 3 tab (Upload/Review, Data & Excel, Dashboard Pembelanjaan)
├── cli.py                        # Mode CLI batch lokal (1 PDF + 1 JPG/JPEG + 1 PNG -> 1 Excel)
├── requirements.txt              # Daftar 6 library Python lokal (tanpa API key)
├── Panduan/
│   └── PANDUAN_SISTEM_TOTAL_DATA_INVOICE.txt  # Panduan lengkap sistem, library, & fungsi tiap file untuk pemula
├── services/
│   ├── models.py                 # Dataclass standar antar modul
│   ├── input_validator.py        # Validasi file input, ekstensi, & keamanan path/symlink
│   ├── ocr_engine.py             # Deteksi Tesseract lokal, batas ukuran gambar, & preprocessing tabel
│   ├── pdf_reader.py             # Baca teks PDF berbasis koordinat + fallback OCR 300 DPI
│   ├── classifier.py             # Klasifikasi dokumen & ekstraksi toko, tanggal, metode bayar, barang, total
│   ├── excel_writer.py           # Penulis/pembaca .xlsx murni Python untuk mode CLI
│   └── web_store.py              # Arsip upload, SHA-256 anti-duplikat, records.json, dashboard & Excel 2 sheet
├── tests/
│   └── test_local_ocr_mvp.py     # 19 automated unit tests (pytest)
├── data/
│   ├── samples/                  # 3 file contoh buatan (Struk-Apotek-Embun.jpg, Struk-Kedai-Kopi.png, Struk-Pembelian-Contoh.pdf)
│   ├── uploads/                  # (Diabaikan Git) Arsip lokal file yang diunggah lewat Web App
│   └── records.json              # (Diabaikan Git) Database mini JSON lokal hasil review
└── output/                       # (Diabaikan Git) File Excel (.xlsx) hasil ekspor
```

## Persyaratan (Requirements)
1. **Python 3.11+** (disarankan memakai virtual environment `.venv`).
2. **Library Python** (`pip install -r requirements.txt`): `streamlit`, `pymupdf`, `Pillow`, `openpyxl`, `pandas`, `pytest`.
3. **Tesseract OCR (Windows, gratis & offline):**
   ```powershell
   winget install --id UB-Mannheim.TesseractOCR -e
   ```

## Cara Menjalankan (PowerShell)

```powershell
# 1. Masuk ke folder proyek & aktifkan .venv
Set-Location "Total Invoice Reader"
.\.venv\Scripts\Activate.ps1

# 2. Pastikan Tesseract OCR siap
python cli.py --check-ocr

# 3. Jalankan Web App di localhost (http://localhost:8501)
python -m streamlit run app.py
```

### Perintah Tambahan
```powershell
# Jalankan mode CLI batch pada 3 file contoh di data/samples/
python cli.py --pdf Struk-Pembelian-Contoh.pdf --jpg Struk-Apotek-Embun.jpg --png Struk-Kedai-Kopi.png

# Jalankan seluruh automated tests (19 tes)
python -m pytest tests/test_local_ocr_mvp.py -v
```

## Roadmap (Upgrade MVP Selanjutnya dari Total Invoice Reader)
- **v2 — Sinkronisasi Google Drive per User (OAuth 2.0):** Tombol *Sign in with Google* agar setiap pengguna dapat mengekspor rekap Excel langsung ke Google Drive pribadi mereka masing-masing menggunakan kredensial OAuth mereka sendiri.
- **v2 — Dukungan Bahasa Indonesia (`ind.traineddata`) otomatis & ekspor CSV/filter per bulan.**
