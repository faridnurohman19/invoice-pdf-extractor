# TNF UK Invoice Extractor

Offline script to extract key fields from Informa / Taylor & Francis (TNF) UK invoices (5 Howick Place, London):
- Order Reference
- Qty (quantity)
- ISBN
- Price (exc. VAT)
- Discount (%)
- Amount (value)

## Folder Structure
```
/extractor-pdf-tnfuk/
├── extract_tnfuk.py   # Main extraction script (GUI + CLI)
├── examples/          # (Optional) Sample PDFs
├── archive/           # (Optional) Old script versions
└── README.md          # This file
```

## Dependencies (offline)
- `pypdf`
- `openpyxl`

Install with: `pip install pypdf openpyxl`

## How to Use

### GUI (recommended)
1. Double-click `extract_tnfuk.py` (or run `python extract_tnfuk.py`).
2. Click **Pilih PDF** to select one or more TNF UK invoice PDFs.
3. Ensure **XLSX** is checked (default). Optionally check **CSV** as well.
4. Click **Extract ▶**.
5. Output files (`*.xlsx` and/or `*.csv`) will be saved in the same folder as the PDFs (or a folder you choose).

### CLI
```bash
# Basic (default XLSX only)
python extract_tnfuk.py path/to/invoice.pdf

# Choose output folder and also generate CSV
python extract_tnfuk.py --pdf path/to/invoice.pdf --dest ./output --out-csv

# Legacy positional (pdf csv xlsx)
python extract_tnfuk.py invoice.pdf invoice.csv invoice.xlsx
```

## Output Columns
| Order Reference | Qty | ISBN | Price | Discount (%) | Amount |
|-----------------|-----|------|-------|--------------|--------|
| e.g., `000520`  | `9` | `978...` | `49.99` | `42` | `260.95` |

## Notes
- The script uses `pypdf` with layout mode and regex to parse lines. It expects the invoice layout to contain lines like:
  ```
  REF   ISBN   Binding   Price   Disc%   UnitPrice   Qty   Value   Code
  ```
  where `Binding` is `Paperback` or `Hardback`, and `Disc%` may be absent (meaning 0%).
- The regex cleans noise like `"Thank you for your order and the received payment."` that sometimes appears glued onto the price field.
- All processing is offline; no OCR or external AI is used.
- If your TNF UK invoices have a different layout, adjust the `TNF_ROW` regex in `extract_tnfuk.py`.

## Sample Data
Place sample TNF UK invoice PDFs (e.g. `invoice.pdf`) in this folder for testing; PDFs are not committed.
