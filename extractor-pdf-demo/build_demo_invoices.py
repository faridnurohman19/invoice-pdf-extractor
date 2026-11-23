#!/usr/bin/env python3
"""Generate DUMMY invoice PDFs for a LinkedIn project demo.
All data is fictional — no real publisher, ISBN, or price. Clearly marked DEMO.
Deps: reportlab (offline). Run: python build_demo_invoices.py
"""
import random
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

random.seed(7)  # reproducible dummy data

INVOICE_NO = "INV-2026-DEMO"
CUSTOMER = "ACME DISTRIBUTION PTE. LTD."
ADDR1 = "123 ORCHARD ROAD"
ADDR2 = "SINGAPORE 456789"
SELLER = "ACME PUBLISHING PTE. LTD."

OUR_REFS = ["DM-0001", "DM-0002", "DM-0003"]
PO_NUMS = ["PO-2026-1001", "PO-2026-1002", "PO-2026-1003"]
BOOKS = [
    # (title, isbn)
    ("Fundamentals of Modern Physics", "9780000000001"),
    ("Introduction to Data Science", "9780000000002"),
    ("Advanced Microeconomics Reader", "9780000000003"),
    ("Human Anatomy Workbook", "9780000000004"),
    ("Organic Chemistry Lab Manual", "9780000000005"),
    ("World History Atlas", "9780000000006"),
    ("Principles of Economics", "9780000000007"),
    ("Linear Algebra Problem Book", "9780000000008"),
    ("Public Speaking Essentials", "9780000000009"),
    ("Digital Marketing Strategy", "9780000000010"),
]

START = 10.00
END = 60.00

LINE = "  DEMO ONLY — FICTIONAL DATA FOR PORTFOLIO — NOT A REAL INVOICE  "

# Faks: halaman A4 (595px) dengan margin 30 kiri & kanan => frame lebar 535px.
# Semua tabel wajib total kolom <= 535 supaya tidak keluar halaman/overlap.
PAGE_W = A4[0]
MARGIN = 30
FRAME = PAGE_W - 2 * MARGIN  # 535


def rnd2(v):
    return round(v, 2)


def build(pdf_path, invoice_no, our_ref, po, date, chosen):
    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=A4,
        leftMargin=MARGIN,
        rightMargin=MARGIN,
        topMargin=28,
        bottomMargin=28,
    )
    elements = []
    styles = getSampleStyleSheet()
    title = styles["Title"]
    title.textColor = colors.HexColor("#2563EB")
    title.fontSize = 17
    normal = styles["Normal"]
    normal.fontSize = 8.5

    elements.append(Paragraph("DEMO INVOICE", title))
    elements.append(Paragraph(LINE, normal))
    elements.append(Spacer(1, 6))

    # 1) brand bar — total 19 * 28 = 532 <= 535
    tb = Table(
        [[SELLER, "DEMO"]],
        colWidths=[12 * 28, 7 * 28],
        hAlign="LEFT",
    )
    tb.setStyle(TableStyle([
        ("FONT", (0, 0), (0, 0), "Helvetica-Bold", 13),
        ("FONT", (1, 0), (1, 0), "Helvetica", 9),
        ("TEXTCOLOR", (1, 0), (1, 0), colors.HexColor("#94a3b8")),
        ("ALIGN", (1, 0), (1, 0), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
    ]))
    elements.append(tb)
    elements.append(Spacer(1, 8))

    # 2) invoice header — total 19 * 28 = 532 <= 535
    hdr = [
        ["INVOICE NUMBER:", invoice_no, "CUSTOMER NO.: ACS-0001"],
        ["INVOICE DATE:", date, "TERMS: DEMO — NO REAL TRANSACTION"],
        ["TAX INVOICE", "", ""],
    ]
    hw = [3.5 * 28, 5.5 * 28, 10 * 28]
    t = Table(hdr, colWidths=hw, hAlign="LEFT")
    t.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#cbd5e1")),
        ("FONT", (0, 0), (-1, -1), "Helvetica", 8.5),
        ("SPAN", (0, 2), (2, 2)),
        ("ALIGN", (1, 0), (1, 1), "LEFT"),
        ("ALIGN", (2, 0), (2, 2), "RIGHT"),
    ]))
    elements.append(t)
    elements.append(Spacer(1, 4))

    # 3) address — lebar 19 * 28 = 532
    addr = [
        ["INVOICE TO:"],
        [CUSTOMER],
        [ADDR1],
        [ADDR2],
    ]
    ta = Table(addr, colWidths=[19 * 28], hAlign="LEFT")
    ta.setStyle(TableStyle([
        ("FONT", (0, 0), (-1, -1), "Helvetica", 9),
        ("TOPPADDING", (0, 0), (-1, -1), 1),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
    ]))
    elements.append(ta)
    elements.append(Spacer(1, 8))

    # 4) meta — total 19 * 28 = 532
    meta = [
        [f"OUR REF:", f"{our_ref}", f"ORDER NUMBER:", f"{invoice_no}_ORD"],
        [f"OUR TAX NUMBER:", "99-0000000", f"CUSTOMER ORDER:", f"{po}"],
    ]
    tm = Table(meta, colWidths=[3 * 28, 6 * 28, 4 * 28, 6 * 28], hAlign="LEFT")
    tm.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#e2e8f0")),
        ("FONT", (0, 0), (-1, -1), "Helvetica", 8.5),
        ("BOX", (0, 0), (-1, -1), 0.3, colors.HexColor("#94a3b8")),
    ]))
    elements.append(tm)
    elements.append(Spacer(1, 12))

    # 5) data table — total kolom harus <= 535. pakai 520.
    header = ["ORDER REF.", "QTY", "ISBN", "TITLE", "UNIT PRICE", "DISC %", "NET AMOUNT"]
    data = [header] + [[
        our_ref, qty, isbn, title, "%.2f" % price, "%s%%" % disc, "%.2f" % amount,
    ] for title, isbn, qty, price, disc, amount in chosen]

    dw = [w * 28 for w in (2.5, 0.9, 2.6, 5.4, 2.5, 1.8, 2.6)]  # sum 18.3*28 = 512.4
    t = Table(data, colWidths=dw, hAlign="LEFT")
    style = TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2563EB")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONT", (0, 0), (-1, 0), "Helvetica-Bold", 8),
        ("FONT", (0, 1), (-1, -1), "Helvetica", 8),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ("GRID", (0, 1), (-1, -1), 0.2, colors.HexColor("#e2e8f0")),
        ("GRID", (0, 0), (-1, 0), 0.2, colors.HexColor("#2563EB")),
    ])
    t.setStyle(style)
    elements.append(t)
    elements.append(Spacer(1, 12))
    elements.append(Paragraph(LINE, normal))
    elements.append(Paragraph("PAYMENT DETAILS OVERLEAF (FICTIONAL) — NO REAL TRANSACTION.", normal))
    doc.build(elements)
    print(f"Built {pdf_path} — {len(chosen)} lines")


# pick 3 random combos of books (10 lines each)
random.shuffle(BOOKS)
s1 = BOOKS[:10]
random.shuffle(BOOKS)
s2 = BOOKS[:10]
random.shuffle(BOOKS)
s3 = BOOKS[:10]
combo = (s1, s2, s3)

qty_pool = [7, 4, 8, 12, 9, 14, 8, 13, 5, 6, 3, 2]
for idx, (sub, (our_ref, po)) in enumerate(zip(combo, zip(OUR_REFS, PO_NUMS))):
    chosen = []
    for j, (title, isbn) in enumerate(sub):
        qty = qty_pool[j % len(qty_pool)]
        price = rnd2(random.uniform(START, END))
        disc = random.choice([0, 5, 10, 15, 20])
        amount = rnd2(price * qty * (1 - disc / 100))
        chosen.append((title, isbn, qty, price, disc, amount))
    invoice_no = f"INV-2026-{100 + idx}"
    build(f"/home/farid/my-script-projects/extractor-pdf-demo/demo_invoices/invoice_{idx+1}.pdf",
          invoice_no, our_ref, po, f"2026-10-{idx+1:02d}", chosen)

print("Done — 3 demo PDFs in demo_invoices/")
