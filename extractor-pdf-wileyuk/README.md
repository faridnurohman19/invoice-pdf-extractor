# Wiley UK Invoice Extractor

Offline script to extract key fields from Wiley UK invoices (John Wiley & Sons Ltd):
- Order Reference
- Qty (quantity)
- ISBN
- Price
- Discount (%)
- Amount

## Folder Structure
```
/extractor-pdf-wileyuk/
├── extract_wileyuk.py   # Main extraction script (GUI + CLI)
├── examples/            # (Optional) Sample PDFs
├── archive/             # (Optional) Old script versions
└── README.md            # This file
```

## Dependencies (offline)
- `pypdf`
- `openpyxl`

Install with: `pip install pypdf openpyxl`

## How to Use

### GUI (recommended)
1. Double-click `extract_wileyuk.py` (or run `python extract_wileyuk.py`).
2. Click **Pilih PDF** to select one or more Wiley UK invoice PDFs.
3. Ensure **XLSX** is checked (default). Optionally check **CSV** as well.
4. Click **Extract ▶**.
5. Output files (`*.xlsx` and/or `*.csv`) will be saved in the same folder as the PDFs (or a folder you choose).

### CLI
```bash
# Basic (default XLSX only)
python extract_wileyuk.py path/to/invoice.pdf

# Choose output folder and also generate CSV
python extract_wileyuk.py --pdf path/to/invoice.pdf --dest ./output --out-csv

# Legacy positional (pdf csv xlsx)
python extract_wileyuk.py invoice.pdf invoice.csv invoice.xlsx
```

## Output Columns
| Order Reference | Qty | ISBN | Price | Discount (%) | Amount |
|-----------------|-----|------|-------|--------------|--------|
| e.g., `000533`  | `1` | `978...` | `93.95` | `50.0` | `46.98` |

## Notes
- The script uses `pypdf` with layout mode and regex to parse lines. It expects the invoice layout to contain lines like:
  ```
  ORDER_REF   QTY   Author ...   BINDING   ISBN   PRICE   DISCOUNT   AMOUNT
  ```
  where `BINDING` is one of `PAPER`, `CLOTH`, `BOARD`, or `PROTECTION`.
- The regex filters out title lines (which also contain ISBN but lack binding and three price fields).
- All processing is offline; no OCR or external AI is used.
- If your Wiley UK invoices have a different layout, adjust the `WILEY_ROW` regex in `extract_wileyuk.py`.

## Sample Data
Place sample Wiley UK invoice PDFs (e.g. `invoice.pdf`) in this folder for testing; PDFs are not committed.
