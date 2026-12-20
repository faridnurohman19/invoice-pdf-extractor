# Extractor PRN UK — Pearson Education Limited (UK)

Ekstrak baris item dari invoice **Pearson Education UK** jadi XLSX/CSV — offline, text-native, tanpa OCR.

Kolom output: **Purchase Order Number · ISBN · ISBN_UK · Product Description · Qty · List Price · Discount % · Net Price · Tax · Line Total · Invoice**

## Setup
```bash
pip install pypdf openpyxl
```
(pypdf baca PDF, openpyxl tulis XLSX)

## Pakai

```bash
# GUI: pilih PDF (bisa banyak) -> XLSX default -> Extract
python extract_prnuk.py

# Satu PDF, XLSX + CSV di folder yang sama
python extract_prnuk.py invoice.pdf --out-csv

# Satu PDF ke folder lain
python extract_prnuk.py invoice.pdf --dest ./out

# Batch semua PDF di folder + gabung jadi satu workbook
python extract_prnuk.py --batch . --dest out --combine

# Tanpa baris TOTAL di XLSX
python extract_prnuk.py invoice.pdf --no-total
```

Di Streamlit (`../app.py`) pilih publisher **PRN UK (Pearson Education UK)** lalu upload PDF.

## Format PDF yang didukung

**Layout 2026** — 1 baris per item, judul bisa lanjut ke baris berikut:
```
PO-000000-IF 9780000000000 Sample Book Title: A Generic
Example Subtitle For Testing
Sample Book Title Continued
US 1 23.99 50 11.99 0.00 11.99
```

**Layout 2025** — ISBN kepotong 12+1 digit, kolom Discount % kosong kalau 0%:
```
00000000 PO-000000 978000000000
6
Sample Book Title: A
Generic Example
For Testing
US 28 20.09 20.09 0.00 562.52
```

Rule parsing:
- Awal baris data = `PO-xxxx <ISBN13>` (layout 2026) atau `<order> PO-xxxx <ISBN 9-12 digit>` (layout 2025).
- Baris lanjutan dianggap judul sampai ketemu "ekor": `<Country 2 huruf> <qty> <list> [discount] <net> <tax> <line total>`.
- Discount kosong → 0%. PDF menulis `50` → disimpan `0.5` (fraksi), sama seperti file expected.
- Judul yang wrap digabung pakai newline (`\n`) di dalam sel, urut sesuai baris di PDF.
- ISBN disimpan sebagai teks (`@`) supaya tidak jadi scientific notation.

## Hasil verifikasi (6 invoice contoh)

Diverifikasi pada beberapa invoice contoh: semua baris cocok 100% di kolom ISBN, Qty, List Price, Discount %, Net Price, dan Line Total.

## Struktur
```
extractor-pdf-prnuk/
├── extract_prnuk.py    # extractor (GUI + CLI)
├── README.md
├── examples/           # hasil sample
├── archive/            # eksperimen lama
└── *.pdf               # contoh PDF (tidak di-commit)
```
