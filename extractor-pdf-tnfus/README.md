# Extractor TNF US — US format

Ekstrak **Order Reference | Qty | ISBN | Price | Discount (%) | Amount** dari invoice PDF Taylor & Francis Group LLC (US format) — offline, tanpa OCR/AI, text-native aja.

## Setup
```bash
pip install pypdf openpyxl
```
Dependencies: `pypdf` (baca + layout) & `openpyxl` (tulis XLSX). Install dengan `pip install pypdf openpyxl`.

## GUI (default, no args)
```bash
python extract_tnfus.py
```
Atau double-click. File picker → pilih **banyak PDF** → checklist output (default XLSX ceklis penuh) → **Extract ▶**.

## CLI
```bash
# Satu PDF, XLSX + CSV di folder sama
python extract_tnfus.py invoice.pdf --dest ./out --out-csv

# Legacy positional
python extract_tnfus.py invoice.pdf /tmp/out.csv /tmp/out.xlsx  # (tidak dipakai)

# Hanya XLSX
python extract_tnfus.py --pdf invoice.pdf --dest ./out
```

## Output
File dinamai sesuai nama PDF (`invoice.xlsx` / `.csv`) → `--dest` (default: folder PDF). Kolom:

| Order Reference | Qty | ISBN        | Price | Discount (%) | Amount |
|-----------------|-----|-------------|-------|--------------|--------|
| 00000001        | 1   | 9780000000000 | 10.00   | 0.0           | 10.00 |

- ISBN disimpan sebagai **teks** (`@`), tidak terpotong jadi scientific notation.
- Harga/amount numerik, tanpa koma ribuan.
- Order Reference diambil dari baris `OUR REF:` di header invoice.

## Layout yang didukung
Baris data di PDF dimulai dengan kata `T&F Books Sale`, diikuti qty, ISBN, judul, unit price, discount %, net value (amount), tax, dst. Multi-halaman otomatis.

## Struktur
```
extractor-pdf-tnfus/
├── extract_tnfus.py
├── README.md
├── examples/   (hasil sample)
├── archive/    (sendi debug lama)
└── *.PDF       (data latihan)
```
