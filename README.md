# Invoice PDF Extractor

**Turn publisher invoice PDFs into clean, analysis-ready spreadsheets — offline, deterministic, no OCR.**

[![tests](https://github.com/faridnurohman19/invoice-pdf-extractor/actions/workflows/tests.yml/badge.svg)](https://github.com/faridnurohman19/invoice-pdf-extractor/actions/workflows/tests.yml)
![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)
![Streamlit](https://img.shields.io/badge/Streamlit-FF4B4B?logo=streamlit&logoColor=white)
![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)

![Invoice PDF Extractor — Streamlit UI running on a fictional demo invoice](docs/screenshots/app-demo.png)

A Streamlit app plus a set of per-publisher Python extractors that read **text-native invoice PDFs** and return one normalized table per invoice — ready to download as **XLSX** or **CSV**.

Built from real operations work: reconciling received quantities and prices against quotations when the supplier only sends a PDF.

---

## The problem

In logistics / e-commerce ops, a very common chore looks like this:

1. A publisher or supplier sends an invoice **as PDF only** — no spreadsheet.
2. You need to compare **quantity, unit price, discount and line total** against the quotation / goods received.
3. So someone retypes every line by hand: Order Ref, Qty, ISBN, Title, Price, Discount, Amount.
4. Copying 50–100 lines per invoice is slow, boring, and error-prone — and Excel happily turns a 13-digit ISBN into `9.78E+12`.

This tool removes step 3.

## What it does

- **Streamlit web app** — pick the publisher format, upload a PDF, get a table, totals, and XLSX/CSV download buttons.
- **6 publisher layouts** supported out of the box (see table below), each with its own deterministic parser.
- **Bundled synthetic DEMO format** — three clearly-marked fictional invoices so anyone can try the app without a real document.
- **Per-publisher CLI + desktop GUI scripts** — batch-process a folder of invoices and optionally merge them into one workbook.
- **Zero network calls after install** — text-layer parsing with `pypdf`, regex line matching, `openpyxl` output. No OCR, no LLM, no API keys.
- **Privacy-minded by default** — uploads are written to a temporary file and deleted after parsing; real invoices and secrets never live in this repo (see [Privacy & data handling](#privacy--data-handling)).

## Supported formats

| Publisher / layout | Extractor | Key columns |
|---|---|---|
| **DEMO** (fictional, for trying the app) | `extractor-pdf-demo/extract_demo_invoice.py` | Order Ref · Qty · ISBN · Title · Unit Price · Disc % · Net Amount |
| **AIS** (Sage / PO invoice) | `extractor-pdf-ais/extract_ais.py` | Qty · ISBN · List Price · Disc % · Unit Price · Disc · Nett Amount |
| **LWW US** (Wolters Kluwer Health) | `extractor-pdf-lwwus/extract_lwwus.py` | Account · Invoice · PO · Qty Ord · Qty Shp · ST · ISBN · Description · Unit Price · DISC% · Amount |
| **PRN UK** (Pearson Education UK) | `extractor-pdf-prnuk/extract_prnuk.py` | PO · ISBN · ISBN_UK · Description · Qty · List Price · Disc % · Net Price · Tax · Line Total · Invoice |
| **TNF UK** (Taylor & Francis UK) | `extractor-pdf-tnfuk/extract_tnfuk.py` | Order Ref · Qty · ISBN · Price (excl. VAT) · Discount % · Amount |
| **TNF US** (Taylor & Francis US) | `extractor-pdf-tnfus/extract_tnfus.py` | Order Ref · Qty · ISBN · Price · Discount % · Amount |
| **Wiley UK** (John Wiley & Sons UK) | `extractor-pdf-wileyuk/extract_wileyuk.py` | Order Ref · Qty · ISBN · Price · Discount % · Amount |

Every extractor exposes the same entry point — `extract_rows_from_pdf(pdf_path) -> list[dict]` — which is what the Streamlit app calls.

## How it works

```mermaid
flowchart LR
    A[Invoice PDF<br/>text-native] --> B[pypdf<br/>layout text extraction]
    B --> C{Per-publisher<br/>regex parser}
    C --> D[Normalized rows<br/>order · qty · ISBN · price · amount]
    D --> E[Streamlit table<br/>totals + preview]
    D --> F[XLSX / CSV download<br/>ISBN kept as text]
```

1. **Extract** — `pypdf` reads each page with `extraction_mode="layout"` so columns stay aligned.
2. **Parse** — the selected publisher's script matches line items with regex tailored to that layout (order reference, qty, ISBN, title, prices).
3. **Normalize** — rows share a predictable schema; columns are ordered by the app, ISBNs stay strings, amounts become numbers.
4. **Present** — the app shows row count, total quantity, total amount, a preview table, and XLSX/CSV download buttons (styled workbook: frozen header, auto filter, sensible column widths).

**Why regex per layout instead of a generic model?** Invoices are structured documents with a fixed column grammar; a deterministic parser is faster, fully offline, auditable, and fails *visibly* (0 rows → a warning) instead of hallucinating numbers. A new publisher layout is a new small parser — not a model retrain.

## Try it locally

```bash
git clone https://github.com/faridnurohman19/invoice-pdf-extractor.git
cd invoice-pdf-extractor
python -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

Then in the app:

1. Keep **Publisher / Format** on **DEMO — fictional invoice (try it)**.
2. Upload `extractor-pdf-demo/demo_invoices/invoice_1.pdf`.
3. Click **Extract** → inspect the table → download **XLSX** or **CSV**.

> The demo invoices are generated by `extractor-pdf-demo/build_demo_invoices.py`; every company name, ISBN and price in them is fictional and the PDFs are stamped *DEMO ONLY — FICTIONAL DATA*.

### CLI example (demo extractor)

```bash
python extractor-pdf-demo/extract_demo_invoice.py \
  --pdf extractor-pdf-demo/demo_invoices/invoice_1.pdf \
  --dest /tmp/demo-out
```

Output: `invoice_1.csv`, `invoice_1.xlsx`, 10 rows, plus a small timing/effort line.

Each production extractor also runs standalone with a CLI (batch + `--combine`) or a Tkinter file picker; see the README inside each `extractor-pdf-*` folder.

## Demo result

| Input — fictional demo invoice (`extractor-pdf-demo/demo_invoices/invoice_1.pdf`) |
|---|
| ![Fictional demo invoice PDF](docs/screenshots/demo-invoice.png) |

On the three bundled fictional invoices (10 line items each, 30 rows total), extraction took **~12 ms per invoice** — measured locally with the project venv; run it yourself to reproduce.

| Order Ref | Qty | ISBN | Title | Unit Price | Disc (%) | Net Amount |
|---|---:|---|---|---:|---:|---:|
| DM-0001 | 7 | 9780000000009 | Public Speaking Essentials | 38.86 | 15 | 231.22 |

ISBN is written to Excel with a text number format (`@`) so it never degrades into scientific notation.

## Project structure

```
invoice-pdf-extractor/
├── app.py                        # Streamlit UI: publisher dropdown, upload, table, totals, downloads
├── extractor-pdf-ais/            # AIS (Sage / PO) layout
├── extractor-pdf-lwwus/          # Wolters Kluwer Health (US)
├── extractor-pdf-prnuk/          # Pearson Education UK
├── extractor-pdf-tnfuk/          # Taylor & Francis UK
├── extractor-pdf-tnfus/          # Taylor & Francis US
├── extractor-pdf-wileyuk/        # John Wiley & Sons UK
├── extractor-pdf-demo/           # Synthetic demo format + generator (all fictional)
│   ├── build_demo_invoices.py
│   ├── extract_demo_invoice.py
│   └── demo_invoices/            # 3 fictional PDFs (tracked, clearly marked)
├── shipment-parent-copier/       # Bonus ops script: copy the parent folder of matching shipment IDs
├── tests/                        # pytest suite over the fictional demo invoices
├── .github/workflows/tests.yml   # CI: install + pytest on push/PR
├── .streamlit/
│   ├── config.toml
│   └── secrets.toml.example      # optional login gate template (no real secrets)
├── requirements.txt
├── requirements-dev.txt
└── LICENSE
```

## Tests & CI

```bash
pip install -r requirements-dev.txt
pytest -q
```

The suite parses the three fictional demo PDFs and asserts row count, schema, ISBN format and positive totals. GitHub Actions runs it on every push and pull request.

## Privacy & data handling

This repo is safe to publish because real documents never enter version control:

- `.gitignore` blocks `*.pdf`, `*.xlsx`, `*.csv` **except** the fictional demo PDFs, plus `.env` and `.streamlit/secrets.toml`.
- No real invoice, customer, account number, price or ISBN is stored here; the demo data is generated by `build_demo_invoices.py`.
- Uploads in the Streamlit app are written to a temporary file only for the duration of parsing and unlinked afterwards.
- **Optional login gate** for hosted deployments: set `APP_PASSWORD` (plus optional `APP_USERNAME`) in Streamlit secrets; compare uses `hmac.compare_digest`. Without it the app runs open, which is fine locally and for the synthetic demo.

## Limitations & roadmap

- **Text-native PDFs only** — scans/images need OCR and are out of scope for now.
- **One parser per layout** — a new publisher format needs a small new extractor.
- **Roadmap**
  - [ ] Publish a hosted demo (Streamlit Community Cloud) locked to the synthetic dataset
  - [ ] Batch upload + merge in the Streamlit UI
  - [ ] Quotation-vs-invoice diff view
  - [ ] Dockerfile for one-command self-hosting

## Tech stack

Python · Streamlit · pandas · pypdf · openpyxl · pytest · GitHub Actions

## License

MIT © 2026 Muhammad Farid Nurohman — see [LICENSE](LICENSE).
