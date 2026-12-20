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
extractor-pdf-ais/
├── extract_ais.py          # Skrip utama ekstraksi (GUI + CLI)
├── invoice.pdf             # Contoh PDF (placeholder)
├── hasil.csv               # Output CSV dari ekstraksi
├── hasil.xlsx              # Output XLSX dari ekstraksi
├── examples/               # Folder PDF contoh
├── archive/                # Versi lama script
└── README.md               # File ini
```

## Cara Pakai

```bash
# Dari dalam folder proyek
python extract_ais.py <path_ke_pdf> [output_csv] [output_xlsx]

# Contoh:
python extract_ais.py invoice.pdf hasil_baru.csv hasil_baru.xlsx
```

## Catatan Teknis

- **Offline only**: Menggunakan `pypdf` dan regex, tidak ada AI atau layanan internet setelah install dependensi
- **Dependencies**: `pypdf`, `openpyxl` (install dengan `pip install pypdf openpyxl`)
- **Format PDF**: Hanya text-native (bukan scan/foto). Jika PDF adalah scan, perlu OCR terpisah
- **Regex**: Desain khusus untuk layout tabel PO dengan kolom tetap Qty-ISBN-Title-ListPrice-Disc-UnitPrice-DiscSGD-Nett

## Kontribusi Selanjutnya

- Tambah PDF contoh lain ke folder `examples/`
- Sesuaikan regex jika layout tabel berbeda
- Tambah fitur OCR untuk PDF scan (menggunakan Tesseract)
