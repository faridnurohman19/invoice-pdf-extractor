# LWW US Invoice Extractor

Offline script to extract data from Wolters Kluwer Health / LIPPINCOTT WILLIAMS & WILKINS (LWW) invoices.

## Columns extracted
- **Order Ref** — Account number
- **Invoice** — Invoice number
- **PO** — Purchase Order number (PO-xxxx)
- **Qty Ord** — Quantity ordered
- **Qty Shp** — Quantity shipped
- **ST** — Status code (DS = Discontinued/Set, blank = normal) — optional field
- **ISBN** — 13-digit or 10-digit book number
- **Description** — Book title (concatenated from wrapped lines)
- **Unit Price** — US list price per unit
- **DISC%** — Discount percentage (0.000 – 50.000)
- **Amount** — Line item total after discount

## Folder structure
```
extractor-pdf-lwwus/
├── extract_lwwus.py   # Main extraction script (GUI + CLI)
├── examples/          # (Optional) sample PDFs
├── archive/           # (Optional) old script versions
├── *.pdf              # Sample invoices
└── README.md          # This file
```

## Dependencies (offline)
- `pypdf` — PDF text extraction (layout mode)
- `openpyxl` — XLSX output with formatting

Install both:
```bash
uv pip install pypdf openpyxl
# or
pip install pypdf openpyxl
```

## How to use

### GUI (recommended)
1. Run `python extract_lwwus.py` (no arguments).
2. Click **Pilih PDF** to select one or more LWW US invoice PDFs.
3. Pick output folder (default = same folder as PDF).
4. Click **Extract ▶** — XLSX files are created in the output folder.

### CLI
```bash
# Single PDF → XLSX in same folder
python extract_lwwus.py invoice.pdf

# With destination folder
python extract_lwwus.py invoice.pdf --dest ./output

# Also generate CSV
python extract_lwwus.py invoice.pdf --out-csv
```

## XLSX format
| Col | Field | Format |
|-----|-------|--------|
| A | Order Ref | text |
| B | Invoice | text |
| C | PO | text |
| D | Qty Ord | integer |
| E | Qty Shp | integer |
| F | ST | text |
| G | ISBN | `@` (text) |
| H | Description | text |
| I | Unit Price | `#,##0.00` |
| J | DISC% | `0.000` |
| K | Amount | `#,##0.00` |

Frozen header row, auto-filter enabled.

## Verified totals (sample PDFs)

Verified against several sample invoice PDFs: extracted row counts and line totals match the invoice subtotals. Sample inputs are excluded from version control.
