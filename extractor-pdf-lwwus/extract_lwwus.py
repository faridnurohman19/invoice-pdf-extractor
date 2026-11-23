#!/usr/bin/env python3
"""
Extractor LWW US — invoice Wolters Kluwer Health (LIPPINCOTT WILLIAMS & WILKINS)
Key columns: Account | Invoice No | PO | Qty Ord | Qty Shp | ST | ISBN | Description | Unit Price | DISC% | Amount
Layout source: pypdf extraction_mode="layout" per halaman, regex per baris data.
Deps: pypdf, openpyxl (offline, tanpa OCR)
GUI (no args): pilih PDF -> checklist XLSX default -> Extract
CLI: python extract_lwwus.py <pdf> [--dest DIR] [--out-csv]
     python extract_lwwus.py --pdf inv.pdf --dest ./out --out-csv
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

# Header:  ACCOUNT      INVOICE   PO          INVOICE DATE   TERMS         DUE DATE
# 000234024166 K4556409 PO-000480 02/04/26 120 DAYS NET 06/05/26
HDR_ROW = re.compile(
    r'^\s*(\d{9,12})\s+([A-Za-z]\d+)\s+(PO-?\d+)\s+'
    r'(\d{2}/\d{2}/\d{2})\s+(.+?)\s+(\d{2}/\d{2}/\d{2})\s*$'
)

# Data row:  QTY ORD  QTY SHP  DESCRIPTION...  ITEM NBR  [ST]  UNIT US  DISC%  ITEM TOTAL
#  10  10  FNDS OF OSTEOPTH MED 5E  9781975198640  179.99  30.000  1,259.93
#  3  3  ATHLETIC TRAINING EXAM  9780781780520  DS  94.99  50.000  142.49
ROW_RE = re.compile(
    r'^\s*(\d+)\s+(\d+)\s+'                       # 1 qty ord, 2 qty shp
    r'(.+?)\s+'                                    # 3 description
    r'(978\d{10}|979\d{10}|\d{9}[\dXx])\s+'        # 4 isbn
    r'(?:(SET|DS)\s+)?'                            # 5 ST optional
    r'([\d,]+\.\d{2})\s+'                          # 6 unit price
    r'([\d.]+)\s+'                                 # 7 disc%
    r'([\d,]+\.\d{2})\s*$'                         # 8 item total
)

# Continuation: 8+ spaces then non-digit text (description wrapped to next line)
CONT_RE = re.compile(r'^\s{8,}[^\d\n]')

# Footer / summary noise to never append to description
FOOTER_NOISE = ('NetOrderTotal', 'PAYABLE', 'Balance', 'TotalOrder', 'AmountPaid',
                'INVOICETO', 'STATUSCODES', 'RETAIN', 'Shipping &', 'EU-VAT',
                'ACK/INVOICEDATE', 'Wolters Kluwer', 'P.O.', 'Hagerstown',
                'Payorprint', 'RETURNTHIS', 'Enclosed', 'U.S.FUNDS')

def clean_price(v):
    if v is None or v == "":
        return None
    try:
        return float(v.replace(',', '').strip())
    except Exception:
        return None
def extract_rows_from_pdf(pdf_path: Path):
    """Extract data rows from a LWW US invoice PDF.
    Returns list of dicts with keys: order_ref, invoice, qty_ord, qty_shp,
    isbn, st, price, discount, total, description.
    """
    reader = PdfReader(str(pdf_path))
    rows = []
    current = None

    # ---- extract header from page 1 ----
    order_ref = invoice = po_num = ""
    for pg in reader.pages:
        try:
            t = pg.extract_text(extraction_mode="layout")
        except Exception:
            t = pg.extract_text()
        if not t:
            continue
        for line in t.split("\n"):
            m = HDR_ROW.search(line)
            if m:
                order_ref, invoice, po_num = m.group(1), m.group(2), m.group(3)
                break
        if order_ref:
            break

    # ---- extract data rows ----
    for pg in reader.pages:
        try:
            t = pg.extract_text(extraction_mode="layout")
        except Exception:
            t = pg.extract_text()
        if not t:
            continue
        for line in t.split("\n"):
            m = ROW_RE.match(line)
            if m:
                if current:
                    rows.append(current)
                current = {
                    "order_ref": order_ref,
                    "invoice": invoice,
                    "po_num": po_num,
                    "qty_ord": int(m.group(1)),
                    "qty_shp": int(m.group(2)),
                    "description": m.group(3).strip(),
                    "isbn": m.group(4),
                    "st": m.group(5) or "",
                    "price": clean_price(m.group(6)),
                    "discount": float(m.group(7)),
                    "total": clean_price(m.group(8)),
                }
            elif CONT_RE.match(line) and current:
                cont = line.strip()
                if cont and not any(kw in cont for kw in FOOTER_NOISE):
                    current["description"] += " " + cont

    if current:
        rows.append(current)
    return rows


def write_csv(rows, csv_path: Path):
    fieldnames = ["Order Ref", "Invoice", "PO", "Qty Ord", "Qty Shp",
                  "ST", "ISBN", "Description", "Unit Price", "DISC%", "Amount"]
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        for r in rows:
            w.writerow({
                "Order Ref": r["order_ref"],
                "Invoice": r["invoice"],
                "PO": r["po_num"],
                "Qty Ord": r["qty_ord"],
                "Qty Shp": r["qty_shp"],
                "ST": r["st"],
                "ISBN": r["isbn"],
                "Description": r["description"],
                "Unit Price": r["price"] if r["price"] is not None else "",
                "DISC%": r["discount"] if r["discount"] is not None else "",
                "Amount": r["total"] if r["total"] is not None else "",
            })
def write_xlsx(rows, xlsx_path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "LWWUS"
    headers = ["Order Ref", "Invoice", "PO", "Qty Ord", "Qty Shp",
               "ST", "ISBN", "Description", "Unit Price", "DISC%", "Amount"]
    ws.append(headers)
    from openpyxl.styles import Font, PatternFill, Alignment
    hdr_fill = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")
    hdr_font = Font(color="FFFFFF", bold=True, size=10)
    for col in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=col)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    # data rows
    for r in rows:
        ws.append([
            r["order_ref"], r["invoice"], r["po_num"],
            r["qty_ord"], r["qty_shp"], r["st"],
            r["isbn"], r["description"],
            r["price"], r["discount"], r["total"],
        ])
    # number formats
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        row[6].number_format = '@'          # ISBN text (col G)
        if isinstance(row[8].value, (int, float)):  # Unit Price (col I)
            row[8].number_format = '#,##0.00'
        if isinstance(row[9].value, (int, float)):  # DISC% (col J)
            row[9].number_format = '0.000'
        if isinstance(row[10].value, (int, float)):  # Amount (col K)
            row[10].number_format = '#,##0.00'
    # col widths: Order Ref, Invoice, PO, Qty Ord, Qty Shp, ST, ISBN, Desc, Price, DISC%, Amount
    widths = [15, 12, 12, 9, 9, 6, 16, 40, 12, 8, 14]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    wb.save(str(xlsx_path))
def run_extract(pdfs, dest: Path, do_xlsx=True, do_csv=False, log_fn=None, terminal_mode=False):
    def _log(m):
        if log_fn:
            log_fn(m)
        elif terminal_mode:
            print(m)
    dest = Path(dest)
    dest.mkdir(parents=True, exist_ok=True)
    ok = 0
    errs = []
    for pdf in pdfs:
        pdf = Path(pdf)
        if not pdf.exists():
            msg = f"Skip (tidak ada): {pdf}"
            _log(msg)
            errs.append(msg)
            continue
        _log(f"-> {pdf.name} ...")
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
        _log(f"  {len(rows)} baris: {rows[0]['isbn']} ... {rows[-1]['isbn']}")
        base = dest / pdf.stem
        per_ok = False
        if do_xlsx:
            out = base.with_suffix(".xlsx")
            c = 1
            while out.exists():
                out = dest / f"{pdf.stem}_{c}.xlsx"
                c += 1
            try:
                write_xlsx(rows, out)
                _log(f"  XLSX: {out.name}")
                per_ok = True
            except Exception as e:
                msg = f"Gagal XLSX {pdf.name}: {e}"
                _log(msg)
                errs.append(msg)
        if do_csv:
            out = base.with_suffix(".csv")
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
    _log(f"Selesai: {ok}/{len(pdfs)} PDF berhasil")
    return ok, errs
def gui_main():
    # Try to import tkinter for GUI

    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox
        _has_tkinter = True
    except Exception:
        _has_tkinter = False

        if _has_tkinter:
            # Full GUI implementation
            root = tk.Tk()
            root.title("Extractor LWW US — Wolters Kluwer")
            root.geometry("720x560")
            root.minsize(680, 520)
            try:
                root.iconbitmap("")
            except Exception:
                pass
            root.update_idletasks()
            x = (root.winfo_screenwidth() // 2) - 360
            y = (root.winfo_screenheight() // 2) - 280
            root.geometry(f"720x560+{x}+{y}")
            root.attributes("-topmost", True)
            root.after(800, lambda: root.attributes("-topmost", False))

            state = {"pdfs": [], "dest": None}
            PAD = 14
            title_font = tkfont.Font(size=11, weight="bold")
            mono = tkfont.Font(family="Consolas", size=9)
            tk.Label(root, text="Extractor LWW US", font=title_font).pack(
                anchor="w", padx=PAD, pady=(PAD, 2)
            )
            tk.Label(
                root,
                text="Invoice Wolters Kluwer Health (LWW) — Account • Invoice • PO • Qty • ISBN • ST • Price • DISC% • Amount. Default XLSX.",
                fg="#64748b",
            ).pack(anchor="w", padx=PAD)

            pdf_frame = tk.LabelFrame(root, text="1. File PDF (bisa banyak)", padx=10, pady=8)
            pdf_frame.pack(fill="x", padx=PAD, pady=(12, 8))
            pdf_var = tk.StringVar(value="Belum ada file dipilih")
            tk.Label(pdf_frame, textvariable=pdf_var, fg="#334155", anchor="w",
                     wraplength=560, justify="left").pack(pady=(0, 6))

            btn_row = tk.Frame(pdf_frame)
            btn_row.pack(fill="x")
            def pick_pdfs():
                paths = filedialog.askopenfilenames(
                    title="Pilih PDF LWW US (bisa banyak)",
                    filetypes=[("PDF files", "*.pdf"), ("All", "*.*")]
                )
                if not paths:
                    return
                state["pdfs"] = [Path(p) for p in paths]
                if len(paths) == 1:
                    pdf_var.set(str(paths[0]))
                    dest_var.set(str(Path(paths[0]).parent))
                else:
                    pdf_var.set(
                        f"{len(paths)} file:\n" + "\n".join(paths[:4])
                        + ("\n..." if len(paths) > 4 else "")
                    )
                    dest_var.set(str(Path(paths[0]).parent))
                log(f"{len(paths)} PDF dipilih")
                upd()
            tk.Button(btn_row, text="Pilih PDF ...", command=pick_pdfs,
                      bg="#2563eb", fg="white", activebackground="#1d4ed8",
                      padx=14, pady=4).pack(side="left")
            tk.Button(btn_row, text="Clear", command=lambda: (
                state.__setitem__("pdfs", []),
                pdf_var.set("Belum ada file dipilih"),
                upd(),
                log("Clear")
            ), padx=10).pack(side="left", padx=(8, 0))

            out_frame = tk.LabelFrame(root, text="2. Output", padx=10, pady=8)
            out_frame.pack(fill="x", padx=PAD, pady=(0, 8))
            dest_row = tk.Frame(out_frame)
            dest_row.pack(fill="x", pady=(0, 8))
            tk.Label(dest_row, text="Folder:").pack(side="left")
            dest_var = tk.StringVar(value="")
            tk.Entry(dest_row, textvariable=dest_var, font=mono).pack(
                side="left", fill="x", expand=True, padx=(8, 6)
            )
            def pick_dest():
                init = dest_var.get() or (
                    str(state["pdfs"][0].parent) if state["pdfs"] else str(Path.home())
                )
                d = filedialog.askdirectory(title="Folder output", initialdir=init)
                if d:
                    dest_var.set(d)
                    log(f"Output: {d}")
            tk.Button(dest_row, text="Browse...", command=pick_dest, padx=10).pack(side="left")
            chk_row = tk.Frame(out_frame)
            chk_row.pack(fill="x")
            var_xlsx = tk.BooleanVar(value=True)
            var_csv = tk.BooleanVar(value=False)
            tk.Checkbutton(chk_row, text="XLSX (default)", variable=var_xlsx).pack(side="left", padx=(0, 16))
            tk.Checkbutton(chk_row, text="CSV", variable=var_csv).pack(side="left")
            tk.Label(chk_row, text="nama = nama PDF + .xlsx/.csv",
                     fg="#94a3b8", font=("TkDefaultFont", 8)).pack(side="right")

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

            def upd():
                ok = len(state["pdfs"]) > 0 and (var_xlsx.get() or var_csv.get())
                extract_btn.configure(state="normal" if ok else "disabled")
                status_var.set(f"{len(state['pdfs'])} PDF siap" if ok else "Pilih PDF & minimal 1 format")
            var_xlsx.trace_add("write", lambda *_: upd())
            var_csv.trace_add("write", lambda *_: upd())

            status_var = tk.StringVar(value="Siap")
            tk.Label(btn_row2, textvariable=status_var, fg="#475569").pack(side="left")
            extract_btn = tk.Button(
                btn_row2, text="Extract ▶", bg="#16a34a", fg="white",
                activebackground="#15803d",
                font=tkfont.Font(weight="bold"), padx=18, pady=6, state="disabled"
            )
            extract_btn.pack(side="right")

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
                extract_btn.configure(state="disabled", text="Processing...")
                status_var.set("Memproses...")
                root.update()
                ok_count, errs = run_extract(pdfs, dest, var_xlsx.get(), var_csv.get(), log_fn=log)
                extract_btn.configure(state="normal", text="Extract ▶")
                if ok_count:
                    status_var.set(f"Selesai: {ok_count} file")
                    if messagebox.askyesno(
                        "Selesai",
                        f"Berhasil: {ok_count} file\nFolder: {dest}\n\nBuka folder?"
                    ):
                        try:
                            import subprocess, os
                            if sys.platform == "win32":
                                os.startfile(dest)   # type: ignore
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
            log("Pilih PDF LWW US dulu — default XLSX di folder yang sama.")
            root.mainloop()
        else:
            # Fallback to console mode
            p = input("Path PDF: ").strip().strip('"').strip("'")
            pdfs = [Path(p)] if p else []
            if not pdfs:
                print("Batal")
                return
            dest = pdfs[0].parent
            run_extract(pdfs, dest, True, False, terminal_mode=True)
            return

    import tkinter as tk
    from tkinter import filedialog, messagebox
    import tkinter.font as tkfont

    root = tk.Tk()
    root.title("Extractor LWW US — Wolters Kluwer")
    root.geometry("720x560")
    root.minsize(680, 520)
    try:
        root.iconbitmap("")
    except Exception:
        pass
    root.update_idletasks()
    x = (root.winfo_screenwidth() // 2) - 360
    y = (root.winfo_screenheight() // 2) - 280
    root.geometry(f"720x560+{x}+{y}")
    root.attributes("-topmost", True)
    root.after(800, lambda: root.attributes("-topmost", False))

    state = {"pdfs": [], "dest": None}
    PAD = 14
    title_font = tkfont.Font(size=11, weight="bold")
    mono = tkfont.Font(family="Consolas", size=9)

    tk.Label(root, text="Extractor LWW US", font=title_font).pack(
        anchor="w", padx=PAD, pady=(PAD, 2)
    )
    tk.Label(
        root,
        text="Invoice Wolters Kluwer Health (LWW) — Account · Invoice · PO · Qty · ISBN · ST · Price · DISC% · Amount. Default XLSX.",
        fg="#64748b",
    ).pack(anchor="w", padx=PAD)

    # 1. PDF file picker
    pdf_frame = tk.LabelFrame(root, text="1. File PDF (bisa banyak)", padx=10, pady=8)
    pdf_frame.pack(fill="x", padx=PAD, pady=(12, 8))
    pdf_var = tk.StringVar(value="Belum ada file dipilih")
    tk.Label(pdf_frame, textvariable=pdf_var, fg="#334155", anchor="w",
             wraplength=560, justify="left").pack(pady=(0, 6))

    btn_row = tk.Frame(pdf_frame)
    btn_row.pack(fill="x")

    def pick_pdfs():
        paths = filedialog.askopenfilenames(
            title="Pilih PDF LWW US (bisa banyak)",
            filetypes=[("PDF files", "*.pdf"), ("All", "*.*")]
        )
        if not paths:
            return
        state["pdfs"] = [Path(p) for p in paths]
        if len(paths) == 1:
            pdf_var.set(str(paths[0]))
            dest_var.set(str(Path(paths[0]).parent))
        else:
            pdf_var.set(
                f"{len(paths)} file:\n" + "\n".join(paths[:4])
                + ("\n..." if len(paths) > 4 else "")
            )
            dest_var.set(str(Path(paths[0]).parent))
        log(f"{len(paths)} PDF dipilih")
        upd()

    tk.Button(btn_row, text="Pilih PDF ...", command=pick_pdfs,
              bg="#2563eb", fg="white", activebackground="#1d4ed8",
              padx=14, pady=4).pack(side="left")
    tk.Button(btn_row, text="Clear", command=lambda: (
        state.__setitem__("pdfs", []),
        pdf_var.set("Belum ada file dipilih"),
        upd(),
        log("Clear")
    ), padx=10).pack(side="left", padx=(8, 0))

    # 2. Output options
    out_frame = tk.LabelFrame(root, text="2. Output", padx=10, pady=8)
    out_frame.pack(fill="x", padx=PAD, pady=(0, 8))
    dest_row = tk.Frame(out_frame)
    dest_row.pack(fill="x", pady=(0, 8))
    tk.Label(dest_row, text="Folder:").pack(side="left")
    dest_var = tk.StringVar(value="")
    tk.Entry(dest_row, textvariable=dest_var, font=mono).pack(
        side="left", fill="x", expand=True, padx=(8, 6)
    )

    def pick_dest():
        init = dest_var.get() or (
            str(state["pdfs"][0].parent) if state["pdfs"] else str(Path.home())
        )
        d = filedialog.askdirectory(title="Folder output", initialdir=init)
        if d:
            dest_var.set(d)
            log(f"Output: {d}")

    tk.Button(dest_row, text="Browse...", command=pick_dest, padx=10).pack(side="left")
    chk_row = tk.Frame(out_frame)
    chk_row.pack(fill="x")
    var_xlsx = tk.BooleanVar(value=True)
    var_csv = tk.BooleanVar(value=False)
    tk.Checkbutton(chk_row, text="XLSX (default)", variable=var_xlsx).pack(side="left", padx=(0, 16))
    tk.Checkbutton(chk_row, text="CSV", variable=var_csv).pack(side="left")
    tk.Label(chk_row, text="nama = nama PDF + .xlsx/.csv",
             fg="#94a3b8", font=("TkDefaultFont", 8)).pack(side="right")

    # 3. Log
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

    # 4. Bottom button row
    btn_row2 = tk.Frame(root)
    btn_row2.pack(fill="x", padx=PAD, pady=(0, PAD))
    status_var = tk.StringVar(value="Siap")
    tk.Label(btn_row2, textvariable=status_var, fg="#475569").pack(side="left")
    extract_btn = tk.Button(
        btn_row2, text="Extract ▶", bg="#16a34a", fg="white",
        activebackground="#15803d",
        font=tkfont.Font(weight="bold"), padx=18, pady=6, state="disabled"
    )
    extract_btn.pack(side="right")

    def upd():
        ok = len(state["pdfs"]) > 0 and (var_xlsx.get() or var_csv.get())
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
        extract_btn.configure(state="disabled", text="Processing...")
        status_var.set("Memproses...")
        root.update()
        ok_count, errs = run_extract(pdfs, dest, var_xlsx.get(), var_csv.get(), log_fn=log)
        extract_btn.configure(state="normal", text="Extract ▶")
        if ok_count:
            status_var.set(f"Selesai: {ok_count} file")
            if messagebox.askyesno(
                "Selesai",
                f"Berhasil: {ok_count} file\nFolder: {dest}\n\nBuka folder?"
            ):
                try:
                    import subprocess, os
                    if sys.platform == "win32":
                        os.startfile(dest)   # type: ignore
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
    log("Pilih PDF LWW US dulu — default XLSX di folder yang sama.")
    root.mainloop()


def cli_main():
    import argparse
    p = argparse.ArgumentParser(
        description="Extractor LWW US — Wolters Kluwer Health (offline)"
    )
    p.add_argument("pdf", nargs="?", help="Path PDF")
    p.add_argument("--pdf", dest="pdf_opt")
    p.add_argument("--dest")
    p.add_argument("--out-csv", action="store_true", help="Tulis CSV juga")
    args, unknown = p.parse_known_args()
    pdf_path = args.pdf_opt or args.pdf or (unknown[0] if unknown else None)
    if pdf_path:
        pdf = Path(pdf_path)
        if not pdf.exists():
            print(f"File tidak ada: {pdf}")
            sys.exit(1)
        dest = Path(args.dest) if args.dest else pdf.parent
        rows = extract_rows_from_pdf(pdf)
        if not rows:
            print("Tidak ada baris ter-extract.")
            sys.exit(1)
        print(f"Extracted {len(rows)} rows dari {pdf.name}")
        dest.mkdir(parents=True, exist_ok=True)
        out = dest / f"{pdf.stem}.xlsx"
        write_xlsx(rows, out)
        print(f"XLSX: {out}")
        if args.out_csv:
            out = dest / f"{pdf.stem}.csv"
            write_csv(rows, out)
            print(f"CSV: {out}")
        return
    gui_main()


if __name__ == "__main__":
    cli_main()
