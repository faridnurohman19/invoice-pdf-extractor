# Demo PDF Invoice Extractor — Project Optimisation

> **Semua data fiktif.** Dummy invoice dibuat ulang dengan `build_demo_invoices.py`, tidak memakai invoice asli, nama publisher, ISBN, maupun harga asli.

Project ini mendemonstrasikan pola ekstraksi data dari PDF invoice (text-native, offline, tanpa OCR) untuk kebutuhan **membandingkan quantity & price dengan barang yang datang dan quotation**.

## 1. Problem
Business biasanya perlu mencocokkan **quantity** dan **price** antara barang yang tiba dengan harga di **quotation**. Problemnya: kadang publisher hanya menyediakan **PDF** (bukan Excel), sehingga user harus menyalin ulang baris demi baris — repetitif, lama, rawan typo.

## 2. Solution
Script Python regex-based untuk pola invoice yang similar (kali ini pattern T&F style):
- Baca PDF text-native via `pypdf` (`extraction_mode="layout"`)
- Regex per baris menangkap Order Ref, Qty, ISBN, Title, Unit Price, Disc %, Net Amount
- Output ke CSV/XLSX dalam detik — bisa batch banyak file, ISBN tetap teks (tidak jadi scientific)
- Tanpa internet, tanpa OCR, tanpa AI setelah install

## 3. Output
Efisiensi naik **>99%** dalam demo (10 baris/invoice ≈ manual 2 menit vs. script 0.01s; untuk invoice 100+ baris, penghematan puluhan menit per invoice).

## Cara pakai
```bash
# (1) Generate ulang demo PDF (opsional — sudah ada di demo_invoices/)
python build_demo_invoices.py

# (2) Ekstrak satu invoice
python extract_demo_invoice.py --pdf demo_invoices/invoice_1.pdf

# Hasil: invoice_1.csv + invoice_1.xlsx di folder yang sama
```

## Isi project
```
extractor-pdf-demo/
├── build_demo_invoices.py     # generate invoice dummy (fiktif)
├── extract_demo_invoice.py   # extractor demo (regex, offline)
├── README.md
└── demo_invoices/            # 3 PDF fiktif + hasil CSV/XLSX
```

## Output columns
| Order Ref | Qty | ISBN        | Title | Unit Price | Disc (%) | Net Amount |
|-----------|-----|-------------|-------|------------|----------|------------|
| DM-0001    | 7   | 9780000000009 | Title | 38.86      | 15       | 231.22     |

## Catatan
- ISBN disimpan sebagai **teks** (`@`) supaya tidak ganda jadi scientific notation.
- Dummy titles pakai ISBN `978000000000x` — semua imajiner.
- Demo = versi sanitasi; pattern diambil dari layout invoice publisher (T&F style) supaya bentuknya relatable.
