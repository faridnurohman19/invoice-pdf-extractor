# Invoice PDF Extractor (Streamlit)

Aplikasi Streamlit sederhana untuk extract data dari PDF invoice berdasarkan publisher.

## Publisher yang didukung
- **AIS** — `extractor-pdf-ais/extract_ais.py`
- **LWW US** — `extractor-pdf-lwwus/extract_lwwus.py`
- **PRN UK** — `extractor-pdf-prnuk/extract_prnuk.py`
- **TNF UK** — `extractor-pdf-tnfuk/extract_tnfuk.py`
- **TNF US** — `extractor-pdf-tnfus/extract_tnfus.py`
- **Wiley UK** — `extractor-pdf-wileyuk/extract_wileyuk.py`

## Cara jalanin (lokal)

1. Install dependencies (disarankan di venv):
   ```bash
   pip install -r requirements.txt
   ```

2. Jalankan Streamlit dari root project:
   ```bash
   streamlit run app.py
   ```

3. Di browser: upload PDF, pilih publisher, klik **Extract**, lalu download XLSX/CSV.

## Catatan
- App ini memanggil fungsi `extract_rows_from_pdf(pdf_path)` dari masing-masing script extractor.
- PDF yang diupload disimpan sementara sebagai temp file saat proses extract, lalu dihapus.
- Kalau hasil kosong, kemungkinan format PDF tidak cocok dengan publisher yang dipilih.
