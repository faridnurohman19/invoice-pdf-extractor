#!/usr/bin/env python3
"""
Extract ISBN, Qty, Price from text-native PDF tables.
Designed for book/invoice PO layouts with columns:
Code | Qty | ISBN | Title | List Price | Disc (%) | Unit Price | Disc (SGD) | Nett Amount

Based on layout analysis from uploaded image.
"""

import sys
import re
import csv
import openpyxl

try:
    import pdfplumber
except ImportError:
    print("Install dependencies: pip install pdfplumber openpyxl")
    sys.exit(1)

# Column indices based on the image analysis:
# 0: Code, 1: Qty, 2: ISBN, 3: Title, 4: List Price, 5: Disc (%), 6: Unit Price, 7: Disc (SGD), 8: Nett Amount
COL_QTY = 1
COL_ISBN = 2
COL_LIST_PRICE = 4
COL_DISC_PCT = 5
COL_UNIT_PRICE = 6
COL_DISC_SGD = 7
COL_NETT = 8

# ISBN-13 pattern (13 digits, may have hyphens stripped)
isbn_pattern = re.compile(r'^\d{13}$')


def clean_price(val):
    """Remove thousand-separator commas and convert to float."""
    if not val:
        return None
    val = val.strip().replace(',', '')
    try:
        return float(val)
    except ValueError:
        return None


def clean_disc_pct(val):
    """Strip % symbol and return integer."""
    if not val:
        return None
    val = val.strip().replace('%', '')
    try:
        return int(val)
    except ValueError:
        return None


def process_pdf(pdf_path, output_csv='hasil.csv', output_xlsx='hasil.xlsx'):
    rows_data = []

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables()
            if not tables:
                # No table detected; could fallback to text extraction
                continue
            for table in tables:
                if not table:
                    continue
                # Assume first row is header; skip it
                data_rows = table[1:]
                for row in data_rows:
                    if not row or len(row) < COL_NETT + 1:
                        continue
                    # Skip rows where first cell looks like a header
                    if row[0] and row[0].strip().lower() in ('code', 'qty', 'isbn', 'title'):
                        continue

                    # --- Qty (col 1) ---
                    qty_raw = row[COL_QTY]
                    qty = int(qty_raw) if qty_raw and qty_raw.strip().isdigit() else None

                    # --- ISBN (col 2) ---
                    isbn_raw = row[COL_ISBN]
                    isbn = isbn_raw.strip() if isbn_raw else None
                    # Optional: validate 13-digit ISBN
                    if isbn:
                        digits_only = re.sub(r'[^0-9]', '', isbn)
                        if not isbn_pattern.match(digits_only):
                            # Not a standard 13-digit ISBN; keep as-is but note
                            pass

                    # --- List Price (col 4) ---
                    list_price = clean_price(row[COL_LIST_PRICE])

                    # --- Disc % (col 5) ---
                    disc_pct = clean_disc_pct(row[COL_DISC_PCT])

                    # --- Unit Price (col 6) ---
                    unit_price = clean_price(row[COL_UNIT_PRICE])

                    # --- Disc (SGD) (col 7) ---
                    disc_sgd = clean_price(row[COL_DISC_SGD])

                    # --- Nett Amount (col 8) ---
                    nett = clean_price(row[COL_NETT])

                    rows_data.append({
                        'qty': qty,
                        'isbn': isbn,
                        'list_price': list_price,
                        'discount_percent': disc_pct,
                        'unit_price': unit_price,
                        'discount_sgd': disc_sgd,
                        'nett_amount': nett,
                    })

    # --- Write CSV ---
    with open(output_csv, 'w', newline='', encoding='utf-8') as f:
        writer = csv.DictWriter(f, fieldnames=[
            'qty', 'isbn', 'list_price', 'discount_percent',
            'unit_price', 'discount_sgd', 'nett_amount'
        ])
        writer.writeheader()
        for r in rows_data:
            writer.writerow({
                k: (v if v is not None else '') for k, v in r.items()
            })

    # --- Write XLSX ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Extracted Data"
    headers = ['Qty', 'ISBN', 'List Price', 'Disc (%)', 'Unit Price', 'Disc (SGD)', 'Nett Amount']
    ws.append(headers)
    for r in rows_data:
        row_vals = [
            r['qty'],
            r['isbn'],
            r['list_price'],
            r['discount_percent'],
            r['unit_price'],
            r['discount_sgd'],
            r['nett_amount']
        ]
        ws.append(row_vals)
    wb.save(output_xlsx)

    print(f"Extracted {len(rows_data)} rows from {pdf_path}")
    print(f"CSV: {output_csv}")
    print(f"XLSX: {output_xlsx}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python extract_pdf.py <path_to_pdf> [output_csv] [output_xlsx]")
        sys.exit(1)
    pdf_path = sys.argv[1]
    csv_out = sys.argv[2] if len(sys.argv) > 2 else 'hasil.csv'
    xlsx_out = sys.argv[3] if len(sys.argv) > 3 else 'hasil.xlsx'
    process_pdf(pdf_path, csv_out, xlsx_out)