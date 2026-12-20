#!/usr/bin/env python3
"""
Extractor PRN UK — invoice Pearson Education Limited (UK)
Kolom: Purchase Order Number | ISBN | ISBN_UK | Product Description |
       Qty | List Price | Discount % | Net Price | Tax | Line Total | Invoice
Engine: pypdf (text mode) + regex per baris, offline tanpa OCR.
Dua layout yang didukung:
  A. layout 2026  -> "PO-000000 IF 9780000000001 Sample Title US 14 47.99 50 23.99 0.00 335.86"
  B. layout 2025  -> "00000000 PO-000000 978000000000" + "1" + judul + "US 28 20.09 20.09 0.00 562.52"
     (ISBN terpotong 12+1 digit, Discount % kosong kalau 0%)
GUI (no args) : pilih PDF -> XLSX default -> Extract
CLI           : python extract_prnuk.py <pdf> [--dest DIR] [--out-csv] [--combine]
                python extract_prnuk.py --batch <folder> --dest DIR --combine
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

HEADERS = [
    "Purchase Order Number",
    "ISBN",
    "ISBN_UK",
    "Product Description",
    "Qty",
    "List Price",
    "Discount %",
    "Net Price",
    "Tax",
    "Line Total",
    "Invoice",
]

# ---------- regex ----------
INV_NO_RE = re.compile(r"Invoice\s+Number\s*:\s*(\d+)", re.I)
PO_HDR_RE = re.compile(r"Purchase Order Number\s*:\s*(.+)", re.I)

# Layout A: baris data diawali PO + ISBN-13 (judul bisa nyambung di baris yg sama)
NEW_START_RE = re.compile(r"^\s*(PO-\S+.*?)\s+(97[89]\d{10})\b\s*(.*)$")

# Layout B: "00000000 PO-000000 978000000000" (ISBN kepotong 12 digit)
OLD_START_RE = re.compile(r"^\s*(\d{6,})\s+(PO-\S+)\s+(\d{9,12})\s*$")
ISBN_TAIL_RE = re.compile(r"^\s*(\d{1,3})\s*$")

# Ekor baris: <COUNTRY 2 huruf> <qty> <list> [disc] <net> <tax> <line total>
# `(.*)` greedy supaya kode negara yang diambil yang paling kanan (judul bisa
# saja mengandung token 2 huruf kapital, mis. "C++").
TAIL_RE = re.compile(
    r"^(.*?)\s*\b([A-Z]{2})\s+"
    r"(\d+)\s+"
    r"([\d,]+\.\d{2})\s+"
    r"(?:([\d,]+(?:\.\d+)?)\s+)?"
    r"([\d,]+\.\d{2})\s+"
    r"([\d,]+\.\d{2})\s+"
    r"([\d,]+\.\d{2})\s*$"
)
# greedy versi eksplisit: pakai pencarian dari kiri dengan prefix .*
TAIL_GREEDY_RE = re.compile(
    r"^.*\b([A-Z]{2})\s+"
    r"(\d+)\s+"
    r"([\d,]+\.\d{2})\s+"
    r"(?:([\d,]+(?:\.\d+)?)\s+)?"
    r"([\d,]+\.\d{2})\s+"
    r"([\d,]+\.\d{2})\s+"
    r"([\d,]+\.\d{2})\s*$"
)


def money(v):
    if v is None:
        return None
    s = str(v).strip().replace(",", "").replace("£", "")
    if s in ("", "-"):
        return 0.0
    try:
        return float(s)
    except ValueError:
        return None


def clean_text(s):
    if s is None:
        return ""
    # rapikan spasi ganda sisa layout PDF, tapi jangan hilangkan baris baru
    parts = [re.sub(r"[ \t]{2,}", " ", p).strip() for p in str(s).split("\n")]
    return "\n".join(p for p in parts if p != "")


def split_tail(line):
    """Kembalikan (prefix_judul, country, qty, list, disc, net, tax, total) atau None.

    Prefix judul = teks sebelum kode negara (bagian judul yang ikut di baris itu).
    Greedy: ambil kode negara paling kanan yang masih menyisakan pola angka valid.
    """
    m = TAIL_RE.match(line)
    if m:
        prefix, country, qty, lst, disc, net, tax, total = m.groups()
        # validasi tambahan: kalau ada diskon, net harus <= list (longgar)
        return clean_text(prefix), country, qty, lst, disc, net, tax, total
    return None


def extract_meta(pages):
    text = "\n".join(pages)
    inv = INV_NO_RE.search(text)
    po = PO_HDR_RE.search(text)
    return (
        inv.group(1) if inv else "",
        clean_text(po.group(1)) if po else "",
    )


def _consume_row(lines, i):
    """Baca satu baris data mulai dari lines[i].

    Return (row_dict_tanpa_invoice, next_index) atau (None, i+1) kalau bukan baris data.
    Mendukung dua layout:
      A. start = "PO-xxx <ISBN13> <judul…>"   (13 digit)
      B. start = "<order> PO-xxx <ISBN 9-12 digit>" lalu digit sisa ISBN di baris berikut
    Judul yang wrap tetap disimpan dengan pemisah "\\n".
    """
    line = lines[i]
    new_m = NEW_START_RE.match(line)
    old_m = None if new_m else OLD_START_RE.match(line)
    if not new_m and not old_m:
        return None, i + 1

    title_parts = []
    tail = None

    if new_m:
        po_raw, isbn, rest = new_m.group(1).strip(), new_m.group(2), new_m.group(3)
        nxt = i + 1
        if rest.strip():
            parsed = split_tail(rest)
            if parsed:
                tail = parsed
                if parsed[0]:
                    title_parts.append(parsed[0])
            else:
                title_parts.append(clean_text(rest))
    else:
        po_raw, isbn = old_m.group(2), old_m.group(3)
        nxt = i + 1
        # lanjutkan ISBN yang terpotong (mis. "978000000000" + "1")
        if len(isbn) < 13 and nxt < len(lines):
            m2 = ISBN_TAIL_RE.match(lines[nxt])
            if m2:
                isbn += m2.group(1)
                nxt += 1

    # lanjut baca baris judul sampai ketemu ekor (country + qty + harga)
    while tail is None and nxt < len(lines):
        parsed = split_tail(lines[nxt])
        if parsed:
            tail = parsed
            if parsed[0]:
                title_parts.append(parsed[0])
            nxt += 1
            break
        title_parts.append(clean_text(lines[nxt]))
        nxt += 1

    if tail is None:      # baris rusak / terpotong halaman: jangan makan halaman
        return None, i + 1

    _, country, qty, lst, disc, net, tax, total = tail
    disc_pct = money(disc)
    if disc_pct is None:          # kolom Discount % kosong -> 0%
        disc_pct = 0.0
    if disc_pct > 1:              # PDF menulis 50 / 40 -> simpan 0.5 / 0.4
        disc_pct = round(disc_pct / 100.0, 6)

    return {
        "po": po_raw,
        "isbn": isbn,
        "description": clean_text("\n".join(title_parts)),
        "country": country,
        "qty": int(qty),
        "list_price": money(lst),
        "discount": disc_pct,
        "net_price": money(net),
        "tax": money(tax),
        "line_total": money(total),
    }, nxt


def extract_rows_from_pdf(pdf_path):
    pdf_path = Path(pdf_path)
    reader = PdfReader(str(pdf_path))
    pages = []
    for pg in reader.pages:
        try:
            pages.append(pg.extract_text() or "")
        except Exception:
            pages.append("")

    invoice_no, _po_hdr = extract_meta(pages)
    if not invoice_no:
        m = re.search(r"(\d{6,})", pdf_path.stem)
        invoice_no = m.group(1) if m else pdf_path.stem

    rows = []
    for text in pages:
        lines = [ln.rstrip() for ln in text.split("\n")]
        i = 0
        while i < len(lines):
            row, i = _consume_row(lines, i)
            if row:
                row["invoice"] = invoice_no
                row["source_pdf"] = pdf_path.name
                rows.append(row)

    return rows


# ---------- writers ----------
def _fmt_row(r):
    isbn = r["isbn"]
    return [
        r["po"],
        isbn,
        f"{isbn}_UK" if isbn else "",
        r["description"],
        r["qty"],
        r["list_price"],
        r["discount"],
        r["net_price"],
        r["tax"],
        r["line_total"],
        int(r["invoice"]) if str(r["invoice"]).isdigit() else r["invoice"],
    ]


def write_csv(rows, csv_path, headers=HEADERS):
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(headers)
        for r in rows:
            w.writerow(_fmt_row(r))


def write_xlsx(rows, xlsx_path, sheet_name="PRNUK", add_total_row=True):
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name[:31]
    ws.append(HEADERS)

    hdr_fill = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")
    hdr_font = Font(color="FFFFFF", bold=True, size=10)
    for col in range(1, len(HEADERS) + 1):
        c = ws.cell(row=1, column=col)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r in rows:
        ws.append(_fmt_row(r))

    last_data_row = ws.max_row
    for row in ws.iter_rows(min_row=2, max_row=last_data_row):
        row[1].number_format = "@"   # ISBN teks
        row[2].number_format = "@"   # ISBN_UK teks
        row[3].alignment = Alignment(vertical="top", wrap_text=True)
        for idx in (5, 7, 8, 9):     # List Price, Net Price, Tax, Line Total (0-based)
            if isinstance(row[idx].value, (int, float)):
                row[idx].number_format = "#,##0.00"
        if isinstance(row[6].value, (int, float)):
            row[6].number_format = "0.00"   # Discount % (0.50 = 50%)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{last_data_row}"

    if add_total_row and rows:
        total_row = last_data_row + 1
        ws.cell(row=total_row, column=4, value="TOTAL").font = Font(bold=True)
        ws.cell(row=total_row, column=5, value=f"=SUM(E2:E{last_data_row})").font = Font(bold=True)
        ws.cell(row=total_row, column=10, value=f"=SUM(J2:J{last_data_row})").font = Font(bold=True)
        ws.cell(row=total_row, column=10).number_format = "#,##0.00"

    widths = [22, 16, 18, 58, 7, 11, 10, 11, 8, 12, 10]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    wb.save(str(xlsx_path))


# ---------- batch ----------
def run_extract(pdfs, dest, do_xlsx=True, do_csv=False, combine=False,
                add_total_row=True, log_fn=None, terminal_mode=False):
    def _log(m):
        if log_fn:
            log_fn(m)
        elif terminal_mode:
            print(m)

    dest = Path(dest)
    dest.mkdir(parents=True, exist_ok=True)
    ok = 0
    errs = []
    all_rows = []

    for pdf in pdfs:
        pdf = Path(pdf)
        if not pdf.exists():
            msg = f"Skip (tidak ada): {pdf}"
            _log(msg)
            errs.append(msg)
            continue
        _log(f"→ {pdf.name} …")
        try:
            rows = extract_rows_from_pdf(pdf)
        except Exception as e:
            msg = f"Error baca {pdf.name}: {e}"
            _log(msg)
            errs.append(msg)
            continue
        if not rows:
            msg = f"Tidak ada baris: {pdf.name}"
            _log(msg)
            errs.append(msg)
            continue

        qty = sum(r["qty"] for r in rows)
        amt = sum((r["line_total"] or 0) for r in rows)
        _log(f"  {len(rows)} baris | qty {qty} | total {amt:,.2f} | inv {rows[0]['invoice']}")
        all_rows.extend(rows)

        per_ok = False
        if do_xlsx:
            out = dest / f"{pdf.stem}.xlsx"
            c = 1
            while out.exists():
                out = dest / f"{pdf.stem}_{c}.xlsx"
                c += 1
            try:
                write_xlsx(rows, out, add_total_row=add_total_row)
                _log(f"  XLSX: {out.name}")
                per_ok = True
            except Exception as e:
                msg = f"Gagal XLSX {pdf.name}: {e}"
                _log(msg)
                errs.append(msg)
        if do_csv:
            out = dest / f"{pdf.stem}.csv"
            c = 1
            while out.exists():
                out = dest / f"{pdf.stem}_{c}.csv"
                c += 1
            try:
                write_csv(rows, out)
                _log(f"  CSV: {out.name}")
                per_ok = True
            except Exception as e:
                msg = f"Gagal CSV {pdf.name}: {e}"
                _log(msg)
                errs.append(msg)
        if per_ok:
            ok += 1

    if combine and all_rows:
        out = dest / "PRNUK_all.xlsx"
        c = 1
        while out.exists():
            out = dest / f"PRNUK_all_{c}.xlsx"
            c += 1
        write_xlsx(all_rows, out, sheet_name="PRNUK_all", add_total_row=add_total_row)
        _log(f"  Gabungan: {out.name} ({len(all_rows)} baris)")

    _log(f"Selesai: {ok}/{len(pdfs)} PDF berhasil")
    return ok, errs


# ---------- GUI ----------
def gui_main():
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox
    except Exception:
        p = input("Path PDF: ").strip().strip('"').strip("'")
        pdfs = [Path(p)] if p else []
        if not pdfs:
            print("Batal")
            return
        run_extract(pdfs, pdfs[0].parent, True, False, terminal_mode=True)
        return

    import tkinter.font as tkfont
    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.title("Extractor PRN UK — PO / ISBN / Qty / Price / Discount / Total")
    root.geometry("700x580")
    root.minsize(660, 520)
    root.update_idletasks()
    x = (root.winfo_screenwidth() // 2) - 350
    y = (root.winfo_screenheight() // 2) - 290
    root.geometry(f"700x580+{x}+{y}")
    root.attributes("-topmost", True)
    root.after(800, lambda: root.attributes("-topmost", False))

    state = {"pdfs": []}
    PAD = 14
    title_font = tkfont.Font(size=11, weight="bold")
    mono = tkfont.Font(family="Consolas", size=9)

    tk.Label(root, text="Extractor PRN UK (Pearson Education UK)", font=title_font).pack(anchor="w", padx=PAD, pady=(PAD, 2))
    tk.Label(
        root,
        text="Invoice Pearson UK — ambil PO · ISBN · Description · Qty · List/Net Price · Discount · Total. Default XLSX.",
        fg="#64748b",
    ).pack(anchor="w", padx=PAD)

    pdf_frame = tk.LabelFrame(root, text="1. File PDF (bisa banyak)", padx=10, pady=8)
    pdf_frame.pack(fill="x", padx=PAD, pady=(12, 8))
    pdf_var = tk.StringVar(value="Belum ada file dipilih")
    tk.Label(pdf_frame, textvariable=pdf_var, fg="#334155", anchor="w", wraplength=560, justify="left").pack(fill="x", pady=(0, 6))
    btn_row = tk.Frame(pdf_frame)
    btn_row.pack(fill="x")
    dest_var = tk.StringVar(value="")

    def pick_pdfs():
        paths = filedialog.askopenfilenames(
            title="Pilih PDF PRN UK (bisa banyak)",
            filetypes=[("PDF files", "*.pdf"), ("PDF files", "*.PDF"), ("All", "*.*")],
        )
        if not paths:
            return
        state["pdfs"] = [Path(p) for p in paths]
        if len(paths) == 1:
            pdf_var.set(str(paths[0]))
        else:
            pdf_var.set(f"{len(paths)} file:\n" + "\n".join(paths[:4]) + ("\n..." if len(paths) > 4 else ""))
        dest_var.set(str(Path(paths[0]).parent))
        log(f"{len(paths)} PDF dipilih")
        upd()

    tk.Button(btn_row, text="Pilih PDF …", command=pick_pdfs, bg="#2563eb", fg="white",
              activebackground="#1d4ed8", padx=14, pady=4).pack(side="left")
    tk.Button(btn_row, text="Clear",
              command=lambda: (state.__setitem__("pdfs", []), pdf_var.set("Belum ada file dipilih"), upd(), log("Clear")),
              padx=10).pack(side="left", padx=(8, 0))

    out_frame = tk.LabelFrame(root, text="2. Output", padx=10, pady=8)
    out_frame.pack(fill="x", padx=PAD, pady=(0, 8))
    dest_row = tk.Frame(out_frame)
    dest_row.pack(fill="x", pady=(0, 8))
    tk.Label(dest_row, text="Folder:").pack(side="left")
    tk.Entry(dest_row, textvariable=dest_var, font=mono).pack(side="left", fill="x", expand=True, padx=(8, 6))

    def pick_dest():
        init = dest_var.get() or (str(state["pdfs"][0].parent) if state["pdfs"] else str(Path.home()))
        d = filedialog.askdirectory(title="Folder output", initialdir=init)
        if d:
            dest_var.set(d)
            log(f"Output: {d}")

    tk.Button(dest_row, text="Browse…", command=pick_dest, padx=10).pack(side="left")
    chk_row = tk.Frame(out_frame)
    chk_row.pack(fill="x")
    var_xlsx = tk.BooleanVar(value=True)
    var_csv = tk.BooleanVar(value=False)
    var_combine = tk.BooleanVar(value=False)
    tk.Checkbutton(chk_row, text="XLSX (default)", variable=var_xlsx).pack(side="left", padx=(0, 14))
    tk.Checkbutton(chk_row, text="CSV", variable=var_csv).pack(side="left", padx=(0, 14))
    tk.Checkbutton(chk_row, text="Gabung 1 file", variable=var_combine).pack(side="left")
    tk.Label(chk_row, text="nama = nama PDF + .xlsx/.csv", fg="#94a3b8",
             font=("TkDefaultFont", 8)).pack(side="right")

    log_frame = tk.LabelFrame(root, text="Log", padx=6, pady=6)
    log_frame.pack(fill="both", expand=True, padx=PAD, pady=(0, 8))
    log_text = tk.Text(log_frame, height=10, font=mono, wrap="word", bg="#f8fafc")
    log_text.pack(fill="both", expand=True)
    log_text.configure(state="disabled")

    def log(msg):
        log_text.configure(state="normal")
        log_text.insert("end", msg + "\n")
        log_text.see("end")
        log_text.configure(state="disabled")
        root.update_idletasks()

    btn_row2 = tk.Frame(root)
    btn_row2.pack(fill="x", padx=PAD, pady=(0, PAD))
    status_var = tk.StringVar(value="Siap")
    tk.Label(btn_row2, textvariable=status_var, fg="#475569").pack(side="left")
    extract_btn = tk.Button(btn_row2, text="Extract ▶", bg="#16a34a", fg="white",
                            activebackground="#15803d", font=tkfont.Font(weight="bold"),
                            padx=18, pady=6, state="disabled")
    extract_btn.pack(side="right")

    def upd():
        ok = bool(state["pdfs"]) and (var_xlsx.get() or var_csv.get())
        extract_btn.configure(state="normal" if ok else "disabled")
        status_var.set(f"{len(state['pdfs'])} PDF siap" if ok else "Pilih PDF & minimal 1 format")

    var_xlsx.trace_add("write", lambda *_: upd())
    var_csv.trace_add("write", lambda *_: upd())

    def do_extract():
        pdfs = state["pdfs"]
        if not pdfs:
            messagebox.showwarning("Pilih PDF", "Pilih minimal 1 PDF")
            return
        if not (var_xlsx.get() or var_csv.get()):
            messagebox.showwarning("Output", "Centang minimal satu")
            return
        dest = Path(dest_var.get().strip()) if dest_var.get().strip() else pdfs[0].parent
        try:
            dest.mkdir(parents=True, exist_ok=True)
        except Exception as e:
            messagebox.showerror("Folder", str(e))
            return
        extract_btn.configure(state="disabled", text="Processing…")
        status_var.set("Memproses…")
        root.update()
        ok_count, errs = run_extract(pdfs, dest, var_xlsx.get(), var_csv.get(),
                                     var_combine.get(), log_fn=log)
        extract_btn.configure(state="normal", text="Extract ▶")
        if ok_count:
            status_var.set(f"Selesai: {ok_count} file")
            if messagebox.askyesno("Selesai", f"Berhasil: {ok_count} file\nFolder: {dest}\n\nBuka folder?"):
                try:
                    import subprocess, os
                    if sys.platform == "win32":
                        os.startfile(dest)  # type: ignore
                    elif sys.platform == "darwin":
                        subprocess.Popen(["open", str(dest)])
                    else:
                        subprocess.Popen(["xdg-open", str(dest)])
                except Exception:
                    pass
        else:
            status_var.set("Gagal — cek Log")
            messagebox.showerror("Gagal", "\n".join(errs[:5]) if errs else "Tidak ada baris")

    extract_btn.configure(command=do_extract)
    log("Pilih PDF PRN UK dulu — default XLSX di folder yang sama.")
    root.mainloop()


# ---------- CLI ----------
def cli_main():
    import argparse
    p = argparse.ArgumentParser(description="Extractor PRN UK (Pearson Education UK) — offline")
    p.add_argument("pdf", nargs="?", help="Path PDF")
    p.add_argument("--pdf", dest="pdf_opt", help="Path PDF")
    p.add_argument("--batch", help="Folder berisi banyak PDF")
    p.add_argument("--dest", help="Folder output (default: folder PDF)")
    p.add_argument("--out-csv", action="store_true", help="Tulis CSV juga")
    p.add_argument("--combine", action="store_true", help="Gabung semua PDF jadi 1 XLSX")
    p.add_argument("--no-total", action="store_true", help="Tanpa baris TOTAL di XLSX")
    args, unknown = p.parse_known_args()

    add_total = not args.no_total

    if args.batch:
        folder = Path(args.batch)
        pdfs = sorted([x for x in folder.iterdir() if x.suffix.lower() == ".pdf"])
        if not pdfs:
            print(f"Tidak ada PDF di {folder}")
            sys.exit(1)
        dest = Path(args.dest) if args.dest else folder
        ok, errs = run_extract(pdfs, dest, True, args.out_csv, args.combine,
                               add_total_row=add_total, terminal_mode=True)
        sys.exit(0 if ok else 2)

    pdf_path = args.pdf_opt or args.pdf or (unknown[0] if unknown else None)
    if not pdf_path:
        gui_main()
        return

    pdf = Path(pdf_path)
    if not pdf.exists():
        print(f"File tidak ada: {pdf}")
        sys.exit(1)
    dest = Path(args.dest) if args.dest else pdf.parent
    dest.mkdir(parents=True, exist_ok=True)
    rows = extract_rows_from_pdf(pdf)
    if not rows:
        print("Tidak ada baris ter-extract. Cek layout PDF.")
        sys.exit(1)
    qty = sum(r["qty"] for r in rows)
    amt = sum((r["line_total"] or 0) for r in rows)
    print(f"Extracted {len(rows)} rows dari {pdf.name} | qty {qty} | total {amt:,.2f}")
    out = dest / f"{pdf.stem}.xlsx"
    write_xlsx(rows, out, add_total_row=add_total)
    print(f"XLSX: {out}")
    if args.out_csv:
        out_csv = dest / f"{pdf.stem}.csv"
        write_csv(rows, out_csv)
        print(f"CSV: {out_csv}")


if __name__ == "__main__":
    cli_main()
