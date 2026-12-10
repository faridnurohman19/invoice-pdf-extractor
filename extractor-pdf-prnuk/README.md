# Extractor PRN UK — Pearson Education Limited (UK)

Ekstrak baris item dari invoice **Pearson Education UK** jadi XLSX/CSV — offline, text-native, tanpa OCR.

Kolom output: **Purchase Order Number · ISBN · ISBN_UK · Product Description · Qty · List Price · Discount % · Net Price · Tax · Line Total · Invoice**

## Setup
```bash
pip install pypdf openpyxl
```
(pypdf baca PDF, openpyxl tulis XLSX — sudah terinstall di venv Hermes)

## Pakai

```bash
# GUI: pilih PDF (bisa banyak) -> XLSX default -> Extract
python extract_prnuk.py

# Satu PDF, XLSX + CSV di folder yang sama
python extract_prnuk.py INV_5602497.pdf --out-csv

# Satu PDF ke folder lain
python extract_prnuk.py INV_5602497.pdf --dest ./out

# Batch semua PDF di folder + gabung jadi satu workbook
python extract_prnuk.py --batch . --dest out --combine

# Tanpa baris TOTAL di XLSX
python extract_prnuk.py INV_5602497.pdf --no-total
```

Di Streamlit (`../app.py`) pilih publisher **PRN UK (Pearson Education UK)** lalu upload PDF.

## Format PDF yang didukung

**Layout 2026** — 1 baris per item, judul bisa lanjut ke baris berikut:
```
PO-000558-IF 9780134546001 Power of People, The: Learn How Successful
Organizations Use Workforce Analytics To Improve
Business Performance
US 1 23.99 50 11.99 0.00 11.99
```

**Layout 2025** — ISBN kepotong 12+1 digit, kolom Discount % kosong kalau 0%:
```
13510031 PO-000472 978032196551
6
Don't Make Me Think, Revisited: A
Common Sense Approach to Web
Usability
US 28 20.09 20.09 0.00 562.52
```

Rule parsing:
- Awal baris data = `PO-xxxx <ISBN13>` (layout 2026) atau `<order> PO-xxxx <ISBN 9-12 digit>` (layout 2025).
- Baris lanjutan dianggap judul sampai ketemu "ekor": `<Country 2 huruf> <qty> <list> [discount] <net> <tax> <line total>`.
- Discount kosong → 0%. PDF menulis `50` → disimpan `0.5` (fraksi), sama seperti file expected.
- Judul yang wrap digabung pakai newline (`\n`) di dalam sel, urut sesuai baris di PDF.
- ISBN disimpan sebagai teks (`@`) supaya tidak jadi scientific notation.

## Hasil verifikasi (6 invoice contoh)

| PDF | Rows | Qty | Line Total |
|---|---|---|---|
| INV_4909633 | 17 | 280 | 7,098.50 |
| INV_4923270 | 3 | 70 | 2,009.30 |
| INV_5602497 | 93 | 476 | 8,914.76 |
| INV_5618296 | 82 | 517 | 10,930.08 |
| INV-5721230 | 31 | 146 | 2,667.44 |
| INV-5736891 | 42 | 244 | 6,327.81 |

Qty & total cocok dengan subtotal/commodity totals di PDF. Untuk `INV_5602497.xlsx` dan `INV_5618296.xlsx` (file expected), semua baris cocok 100% di kolom ISBN, Qty, List Price, Discount %, Net Price, dan Line Total.

## Struktur
```
extractor-pdf-prnuk/
├── extract_prnuk.py    # extractor (GUI + CLI)
├── README.md
├── examples/           # hasil sample
├── archive/            # eksperimen lama
└── INV*.pdf            # data latihan
```
