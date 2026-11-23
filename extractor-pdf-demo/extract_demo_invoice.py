#!/usr/bin/env python3
"""
Demo PDF extractor — companion to build_demo_invoices.py
Extracts ORDER REF / QTY / ISBN / TITLE / UNIT PRICE / DISC % / NET AMOUNT
from demo invoice PDFs (fictional data only). Offline, text-native, no OCR.

Pattern matched: the PDFs mirror the layout of publisher invoice PDFs
(namely the "T&F style" order lines), so the same regex approach used in
production extractors is demonstrated here on sanitized data.

Output: CSV + XLSX named after the input PDF.

Run:  python extract_demo_invoice.py --pdf demo_invoices/invoice_1.pdf
"""
import sys
import re
import csv
from pathlib import Path

try:
    from pypdf import PdfReader
except ImportError:
    print("Install: pip install pypdf openpyxl")
    sys.exit(1)
import openpyxl

# Regex per-line: ORDER REF  QTY  ISBN  TITLE  UNIT PRICE  DISC%  NET AMOUNT
# Sample layout line (pypdf layout mode):
#   '  DM-0001             7        9780000000009        Public Speaking Essentials             38.86                 15%            231.22'
DEMO_ROW = re.compile(
    r'^\s*'
    r'(\S+)\s+'            # 1 order ref
    r'(\d+)\s+'            # 2 qty
    r'(97[89]\d{10})\s+'   # 3 isbn
    r'(.+?)\s+'            # 4 title
    r'([\d,]+\.\d{2})\s+'  # 5 unit price
    r'(\d+)%\s+'           # 6 disc %
    r'([\d,]+\.\d{2})'     # 7 net amount
)

FIELDS = ["Order Ref", "Qty", "ISBN", "Title", "Unit Price", "Disc (%)", "Net Amount"]


def clean_float(v):
    try:
        return float(str(v).replace(",", "").strip())
    except Exception:
        return None


def extract_rows_from_pdf(pdf_path):
    reader = PdfReader(str(pdf_path))
    rows = []
    for page in reader.pages:
        try:
            text = page.extract_text(extraction_mode="layout")
        except Exception:
            text = page.extract_text()
        if not text:
            continue
        for line in text.split("\n"):
            m = DEMO_ROW.search(line)
            if not m:
                continue
            order_ref, qty, isbn, title, up, disc, net = m.groups()
            rows.append({
                "order_ref": order_ref,
                "qty": int(qty),
                "isbn": isbn,
                "title": title.strip(),
                "price": clean_float(up),
                "discount": float(disc),
                "amount": clean_float(net),
            })
    return rows


def write_csv(rows, path):
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS)
        w.writeheader()
        for r in rows:
            w.writerow({
                "Order Ref": r["order_ref"],
                "Qty": r["qty"],
                "ISBN": r["isbn"],
                "Title": r["title"],
                "Unit Price": r["price"],
                "Disc (%)": r["discount"],
                "Net Amount": r["amount"],
            })


def write_xlsx(rows, path):
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Demo Extract"
    ws.append(FIELDS)
    fill = PatternFill("solid", fgColor="2563EB")
    for c in range(1, len(FIELDS) + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for r in rows:
        ws.append([r["order_ref"], r["qty"], r["isbn"], r["title"], r["price"], r["discount"], r["amount"]])
    for row in ws.iter_rows(min_row=2):
        row[2].number_format = "@"      # ISBN text
        for idx in (4, 6):
            if isinstance(row[idx].value, (int, float)):
                row[idx].number_format = "#,##0.00"
    widths = [16, 6, 14, 42, 11, 8, 12]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    wb.save(str(path))


def main():
    import argparse
    ap = argparse.ArgumentParser(description="Demo invoice extractor (fictional data)")
    ap.add_argument("--pdf", required=True)
    ap.add_argument("--dest", default=None)
    args = ap.parse_args()
    pdf = Path(args.pdf)
    if not pdf.exists():
        print(f"File tidak ada: {pdf}")
        sys.exit(1)
    rows = extract_rows_from_pdf(pdf)
    print(f"Extracted {len(rows)} rows dari {pdf.name}")
    dest = Path(args.dest) if args.dest else pdf.parent
    dest.mkdir(parents=True, exist_ok=True)
    csv_path = dest / f"{pdf.stem}.csv"
    xlsx_path = dest / f"{pdf.stem}.xlsx"
    write_csv(rows, csv_path)
    write_xlsx(rows, xlsx_path)
    print(f"CSV : {csv_path}")
    print(f"XLSX: {xlsx_path}")

    # Demo metric: rows/sec + estimated manual effort vs automation
    import time
    t0 = time.time()
    extract_rows_from_pdf(pdf)
    dt = time.time() - t0
    manual_sec_per_row = 12  # copy/retype QTY+ISBN+3 prices per line by hand
    manual_total = len(rows) * manual_sec_per_row
    auto_total = dt * 10  # rough overhead for running the script + sanity check
    pct = (1 - auto_total / manual_total) * 100
    print(f"\n--- Effisiensi demo (invoice ini) ---")
    print(f"Rows: {len(rows)}")
    print(f"Waktu ekstraksi script: {dt:.3f}s")
    print(f"Estimasi manual (12s/baris): {manual_total/60:.1f} menit")
    print(f"Estimasi otomatis: {auto_total:.2f}s")
    print(f"Peningkatan efisiensi ≈ {pct:.0f}%")


if __name__ == "__main__":
    main()
