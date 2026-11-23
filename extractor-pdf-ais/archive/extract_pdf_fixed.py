#!/usr/bin/env python3
"""
Extract ISBN, Qty, Price data from text-native PDF with multi-line rows.
Specifically handles the format where:
- Qty, ISBN, Title (first part) are on line 1
- List Price, Disc%, Unit Price, Disc(SGD), Nett Amount are on line 2
But uses coordinate-based extraction for robustness.

Based on analysis of the actual PDF layout.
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

# Column boundaries from PDF analysis (in points, left inclusive, right exclusive)
COL_BOUNDS = [
    (22.86,  62.22),   # 0 Code
    (62.22,  87.66),   # 1 Qty
    (87.66, 160.16),   # 2 ISBN
    (160.16,333.49),   # 3 Title
    (333.49,379.09),   # 4 List Price
    (379.09,414.97),   # 5 Disc (%)
    (414.97,460.6),    # 6 Unit Price
    (460.6,  512.92),  # 7 Disc (SGD)
    (512.92, 571.5),   # 8 Nett Amount
]

COL_NAMES = ['Code', 'Qty', 'ISBN', 'Title', 'List Price', 'Disc (%)', 'Unit Price', 'Disc (SGD)', 'Nett Amount']
# Indices we actually need for output
OUT_INDICES = [1, 2, 4, 5, 6, 7, 8]  # Qty, ISBN, List Price, Disc %, Unit Price, Disc (SGD), Nett Amount
OUT_NAMES = ['Qty', 'ISBN', 'List Price', 'Disc (%)', 'Unit Price', 'Disc (SGD)', 'Nett Amount']

def clean_isbn(val):
    """Return ISBN as string, stripping spaces/hyphens but preserving digits."""
    if not val:
        return None
    # Keep only digits and X, but for this PDF we know it's all digits 13-long
    digits = re.sub(r'[^0-9X]', '', val.upper())
    # Basic ISBN-13 validation (could add checkdigit)
    if len(digits) == 13 and digits.isdigit():
        return digits
    return val if val else None  # fallback to original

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
    """Strip % symbol and return integer or float."""
    if not val:
        return None
    val = val.strip().replace('%', '')
    try:
        # Handle both integer and float percentages
        if '.' in val:
            return float(val)
        else:
            return int(val)
    except ValueError:
        return None

def extract_table_from_pdf(pdf_path):
    """Extract table data using coordinate-based word grouping."""
    rows_data = []

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            # Extract words with position info
            words = page.extract_words(
                x_tolerance=2, 
                y_tolerance=2, 
                keep_blank_chars=False,
                use_text_flow=False  # Important: get exact positioning
            )
            
            if not words:
                continue
                
            # Sort words by top (y), then x0 (left)
            words_sorted = sorted(words, key=lambda w: (w['top'], w['x0']))
            
            # Group words into rows by vertical proximity
            # Tolerance: 3 points vertical difference
            row_groups = []
            current_group = []
            last_top = None
            
            for w in words_sorted:
                if last_top is None or abs(w['top'] - last_top) <= 3.0:
                    current_group.append(w)
                else:
                    if current_group:
                        row_groups.append(current_group)
                    current_group = [w]
                last_top = w['top']
            
            if current_group:
                row_groups.append(current_group)
            
            # Process each row group
            for group in row_groups:
                if not group:
                    continue
                    
                # Sort group by x0 (left to right)
                group_sorted = sorted(group, key=lambda w: w['x0'])
                
                # Initialize column collectors
                col_texts = [''] * len(COL_BOUNDS)
                
                # Assign each word to a column based on x0 position
                for w in group_sorted:
                    x0 = w['x0']
                    text = w['text']
                    
                    # Find which column this word belongs to
                    col_idx = None
                    for i, (x_start, x_end) in enumerate(COL_BOUNDS):
                        if x_start <= x0 < x_end:
                            col_idx = i
                            break
                    
                    # If word falls outside defined columns, skip or assign to nearest
                    if col_idx is None:
                        # Find closest column
                        distances = [abs(x0 - ((x_start + x_end) / 2)) for x_start, x_end in COL_BOUNDS]
                        col_idx = distances.index(min(distances))
                    
                    # Append text with space if not first in column
                    if col_texts[col_idx]:
                        col_texts[col_idx] += ' ' + text
                    else:
                        col_texts[col_idx] = text
                
                # Skip rows that look like headers (contain column names)
                first_col_text = col_texts[0].lower() if col_texts[0] else ''
                if any(header in first_col_text for header in ['code', 'qty', 'isbn', 'title']):
                    continue
                
                # Skip empty rows (all columns empty or just whitespace)
                if all(not t or t.isspace() for t in col_texts):
                    continue
                
                # Extract the fields we need
                try:
                    qty_raw = col_texts[1] if len(col_texts) > 1 else ''
                    isbn_raw = col_texts[2] if len(col_texts) > 2 else ''
                    list_price_raw = col_texts[4] if len(col_texts) > 4 else ''
                    disc_pct_raw = col_texts[5] if len(col_texts) > 5 else ''
                    unit_price_raw = col_texts[6] if len(col_texts) > 6 else ''
                    disc_sgd_raw = col_texts[7] if len(col_texts) > 7 else ''
                    nett_raw = col_texts[8] if len(col_texts) > 8 else ''
                    
                    # Clean and validate
                    qty = int(qty_raw) if qty_raw.strip().isdigit() else None
                    isbn = clean_isbn(isbn_raw)
                    list_price = clean_price(list_price_raw)
                    disc_pct = clean_disc_pct(disc_pct_raw)
                    unit_price = clean_price(unit_price_raw)
                    disc_sgd = clean_price(disc_sgd_raw)
                    nett = clean_price(nett_raw)
                    
                    # Basic validation: must have Qty and ISBN at minimum
                    if qty is not None and isbn is not None:
                        rows_data.append({
                            'qty': qty,
                            'isbn': isbn,
                            'list_price': list_price,
                            'discount_percent': disc_pct,
                            'unit_price': unit_price,
                            'discount_sgd': disc_sgd,
                            'nett_amount': nett,
                        })
                except (ValueError, IndexError) as e:
                    # Skip malformed rows but continue processing
                    continue
    
    return rows_data

def write_output(rows_data, csv_path, xlsx_path):
    """Write extracted data to CSV and XLSX files."""
    # Write CSV
    with open(csv_path, 'w', newline='', encoding='utf-8') as f:
        writer = csv.DictWriter(f, fieldnames=OUT_NAMES)
        writer.writeheader()
        for row in rows_data:
            # Convert None to empty string for CSV
            csv_row = {k: ('' if v is None else v) for k, v in row.items()}
            writer.writerow(csv_row)
    
    # Write XLSX
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Extracted Data"
    
    # Header
    ws.append(OUT_NAMES)
    
    # Data rows
    for row in rows_data:
        out_row = [
            row['qty'],
            row['isbn'],
            row['list_price'],
            row['discount_percent'],
            row['unit_price'],
            row['discount_sgd'],
            row['nett_amount']
        ]
        ws.append(out_row)
    
    wb.save(xlsx_path)

def main():
    if len(sys.argv) < 2:
        print("Usage: python extract_pdf_fixed.py <path_to_pdf> [output_csv] [output_xlsx]")
        print("Example: python extract_pdf_fixed.py invoice.pdf hasil.csv hasil.xlsx")
        sys.exit(1)
    
    pdf_path = sys.argv[1]
    csv_path = sys.argv[2] if len(sys.argv) > 2 else 'hasil.csv'
    xlsx_path = sys.argv[3] if len(sys.argv) > 3 else 'hasil.xlsx'
    
    print(f"Processing: {pdf_path}")
    rows = extract_table_from_pdf(pdf_path)
    
    if not rows:
        print("No data rows extracted. Checking if PDF is accessible...")
        sys.exit(1)
    
    print(f"Extracted {len(rows)} rows")
    write_output(rows, csv_path, xlsx_path)
    print(f"CSV saved to: {csv_path}")
    print(f"XLSX saved to: {xlsx_path}")
    
    # Show first few rows as preview
    print("\nPreview of first 3 rows:")
    for i, row in enumerate(rows[:3]):
        print(f"  {i+1}: Qty={row['qty']}, ISBN={row['isbn']}, List Price={row['list_price']}")

if __name__ == "__main__":
    main()