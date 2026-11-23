# PDF ISBN & Qty Extractor

Proyek offline untuk mengekstrak data dari PDF purchase order/invoice yang berisi:
- Qty (jumlah)
- ISBN (13-digit)
- List Price (harga list)
- Disc (%) (diskon persen)
- Unit Price (harga satuan)
- Disc (SGD) (diskon dalam SGD)
- Nett Amount (jumlah bersih)

## Struktur Folder

```
/pdf-isbn-extractor/
├── extract_pdf_simple.py   # Skrip utama ekstraksi
├── PO000557_Sage.pdf       # Sumber PDF contoh (dari YV)
├── hasil.csv               # Output CSV dari ekstraksi
├── hasil.xlsx              # Output XLSX dari ekstraksi
├── examples/               # Folder PDF contoh lain
└── README.md               # File ini
```

## Cara Pakai

```bash
# Dari dalam folder proyek
python extract_pdf_simple.py <path_ke_pdf> [output_csv] [output_xlsx]

# Contoh:
python extract_pdf_simple.py PO000557_Sage.pdf hasil_baru.csv hasil_baru.xlsx
```

## Catatan Teknis

- **Offline only**: Menggunakan `pypdf` dan regex, tidak ada AI atau layanan internet setelah install dependensi
- **Dependencies**: `pypdf`, `openpyxl` (sudah terinstall di Hermes venv)
- **Format PDF**: Hanya text-native (bukan scan/foto). Jika PDF adalah scan, perlu OCR terpisah
- **Regex**: Desain khusus untuk layout tabel PO dengan kolom tetap Qty-ISBN-Title-ListPrice-Disc-UnitPrice-DiscSGD-Nett

## Kontribusi Selanjutnya

- Tambah PDF contoh lain ke folder `examples/`
- Sesuaikan regex jika layout tabel berbeda
- Tambah fitur OCR untuk PDF scan (menggunakan Tesseract)
