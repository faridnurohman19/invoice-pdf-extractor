# 📄 From 2-minute manual copy-paste → 0.01s — PDF Invoice Extractor

In logistics/e-commerce, someone still retypes QTY + ISBN + price line-by-line whenever a publisher only sends a **PDF** (no Excel). Tally against goods received? Same grind. Every. Single. Order.

I built a small Python tool that does it with regex on text-native PDFs — offline, no OCR, no AI. Same pattern across publisher invoice styles.

**The 30-second version:**

**1️⃣ Problem** — Comparing received quantity & price vs. the quotation is a repetitive, manual, error-prone copy task when you only get a PDF.

**2️⃣ Solution** — A regex parser per line: Order Ref · Qty · ISBN · Unit Price · Disc % · Net Amount → CSV/XLSX in seconds, ISBN kept as text so it never breaks into scientific notation. Batch = even faster.

**3️⃣ Output** — Efficiency lift >50% (in our demo: ~2 min/invoice manual → 0.01s per invoice, and the gap only grows on 100+ line invoices).

I built it on **dummy invoices** — every ISBN & price is fictional (protected — no real publisher data leaked). Pattern is reusable per-vendor layout.

Demo + script here.

*Repo/self-written tool for project optimisation. Views = mine.*
