#!/usr/bin/env python3
"""
Extractor TNF US — invoice Taylor & Francis Group LLC (US format)
Key columns: Order Reference | Qty | ISBN | Price | Discount (%) | Amount
Layout source: pypdf extraction_mode="layout" per halaman, regex per baris data.
Deps: pypdf, openpyxl (offline, tanpa OCR)
GUI (no args): pilih PDF -> checklist XLSX default -> Extract
CLI: python extract_tnfus.py <pdf> [--dest DIR] [--out-csv]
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

# TNF US data row pattern (after skipping leading "T&F Books Sale")
# Example line: '  T&F Books Sale         7       9781630919504    Everyday Assessment for Special      40.37       0.000%        282.59         0.00         0.00'
# We'll split by 2+ spaces and ignore empty.
# Expected fields after split: ['T&F', 'Books', 'Sale', '7', '9781630919504', 'Everyday', 'Assessment', 'for', 'Special', '40.37', '0.000%', '282.59', '0.00', '0.00']
# That's messy because title is split.
# Better: use regex that captures quantity, isbn, title (non-price), price, discount, net, tax, extra.
# Let's define regex:
#   ^\s*T&F Books Sale\s+          # static prefix
#   (\d+)\s+                       # quantity
#   (97[89]\d{10})\s+              # ISBN
#   (.+?)\s+                       # title (non-greedy until we see a price-like number)
#   ([\d,]+\.\d{2})\s+             # unit price
#   ([\d,]+\.\d{3})%\s+            # discount with three decimals (but could be variable)
#   ([\d,]+\.\d{2})\s+             # net amount
#   ([\d,]+\.\d{2})\s+             # tax
#   ([\d,]+\.\d{2})                # maybe extra?
# However we saw discount as 0.000% (three decimals) but could be integer like 0%? We'll make discount optional decimals.
# Also title may contain numbers? Probably not.
# We'll make discount as ([\d,]+\.\d{1,3})% to allow 1-3 decimals.
# Also we can ignore tax and extra fields.
TNFUS_ROW = re.compile(
    r'^\s*T&F Books Sale\s+'        # static prefix
    r'(\d+)\s+'                     # 1 quantity
    r'(97[89]\d{10})\s+'            # 2 ISBN
    r'(.+?)\s+'                     # 3 title (up to price)
    r'([\d,]+\.\d{2})\s+'           # 4 unit price
    r'([\d,]+\.\d{1,3})%\s+'        # 5 discount
    r'([\d,]+\.\d{2})\s+'           # 6 net amount
    r'([\d,]+\.\d{2})\s+'           # 7 tax (ignore)
    r'([\d,]+\.\d{2})'              # 8 extra (ignore)
)

# Header parsing for Order Reference
OUR_REF_PAT = re.compile(r'OUR REF:\s*(\d+)')
ORDER_NUM_PAT = re.compile(r'ORDER NUMBER:\s*(\d+)')

def clean_price(v):
    if v is None or v == "":
        return None
    try:
        return float(v.replace(',', '').strip())
    except:
        return None

def extract_rows_from_pdf(pdf_path: Path):
    reader = PdfReader(str(pdf_path))
    # First, find Order Reference from header (first two pages)
    order_ref = ""
    for pg in reader.pages[:2]:
        try:
            t = pg.extract_text(extraction_mode="layout")
        except Exception:
            t = pg.extract_text()
        if t:
            m = OUR_REF_PAT.search(t)
            if m:
                order_ref = m.group(1)
                break
            m2 = ORDER_NUM_PAT.search(t)
            if m2:
                order_ref = m2.group(1)
                break
    # If not found, leave blank
    layouts = []
    for pg in reader.pages:
        try:
            t = pg.extract_text(extraction_mode="layout")
        except Exception:
            t = pg.extract_text()
        if t:
            layouts.extend(t.split("\n"))
    rows = []
    for line in layouts:
        if "T&F Books Sale" not in line:
            continue
        m = TNFUS_ROW.search(line)
        if not m:
            continue
        qty, isbn, title, price_s, disc_s, net_s, tax_s, extra_s = m.groups()
        rows.append({
            "order_ref": order_ref,
            "isbn": isbn,
            "qty": int(qty),
            "title": title.strip(),
            "price": clean_price(price_s),
            "discount": float(disc_s),
            "amount": clean_price(net_s),
        })
    return rows

def write_csv(rows, csv_path: Path):
    fieldnames = ["Order Reference", "Qty", "ISBN", "Price", "Discount (%)", "Amount"]
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        for r in rows:
            w.writerow({
                "Order Reference": r["order_ref"] or "",
                "Qty": r["qty"] if r["qty"] is not None else "",
                "ISBN": r["isbn"] or "",
                "Price": r["price"] if r["price"] is not None else "",
                "Discount (%)": r["discount"] if r["discount"] is not None else "",
                "Amount": r["amount"] if r["amount"] is not None else "",
            })

def write_xlsx(rows, xlsx_path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TNFUS"
    headers = ["Order Reference", "Qty", "ISBN", "Price", "Discount (%)", "Amount"]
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
    for r in rows:
        ws.append([r["order_ref"], r["qty"], r["isbn"], r["price"], r["discount"], r["amount"]])
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        row[2].number_format = '@'  # ISBN text (col C)
        for idx in (3, 5):  # Price (D), Amount (F)
            if isinstance(row[idx].value, (int, float)):
                row[idx].number_format = '#,##0.00'
        # Discount as number with 2 decimals
        if isinstance(row[4].value, (int, float)):
            row[4].number_format = '0.00'
    widths = [18, 8, 16, 10, 12, 12]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    wb.save(str(xlsx_path))

# ---------- batch ----------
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
        _log(f"  {len(rows)} baris: {rows[0]['isbn']} … {rows[-1]['isbn']}")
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
    if ok == 0 and (do_xlsx or do_csv):
        actual = sum(1 for p in pdfs if (dest / f"{Path(p).stem}.xlsx").exists() or (dest / f"{Path(p).stem}.csv").exists())
        if actual:
            ok = actual
    _log(f"Selesai: {ok}/{len(pdfs)} PDF berhasil")
    return ok, errs

# ---------- GUI ----------
def gui_main():
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox
        has_gui = True
    except:
        has_gui = False
    if not has_gui:
        try:
            import tkinter as tk
            from tkinter import filedialog
            root = tk.Tk()
            root.withdraw()
            root.attributes('-topmost', True)
            paths = filedialog.askopenfilenames(title="Pilih PDF TNF US", filetypes=[("PDF", "*.pdf")])
            root.destroy()
            pdfs = [Path(p) for p in paths] if paths else []
        except:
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
    root = tk.Tk()
    root.title("Extractor TNF US — Order Ref / Qty / ISBN / Price / Discount / Amount")
    root.geometry("720x560")
    root.minsize(680, 520)
    try:
        root.iconbitmap("")
    except:
        pass
    root.update_idletasks()
    x = (root.winfo_screenwidth() // 2) - 360
    y = (root.winfo_screenheight() // 2) - 280
    root.geometry(f"720x560+{x}+{y}")
    root.attributes('-topmost', True)
    root.after(800, lambda: root.attributes('-topmost', False))
    state = {"pdfs": [], "dest": None}
    PAD = 14
    import tkinter.font as tkfont
    title_font = tkfont.Font(size=11, weight="bold")
    mono = tkfont.Font(family="Consolas", size=9)
    tk.Label(root, text="Extractor TNF US", font=title_font).pack(anchor="w", padx=PAD, pady=(PAD, 2))
    tk.Label(root, text="Invoice TNF US — Order Reference · Qty · ISBN · Price · Discount · Amount. Default XLSX.", fg="#64748b").pack(anchor="w", padx=PAD)
    pdf_frame = tk.LabelFrame(root, text="1. File PDF (bisa banyak)", padx=10, pady=8)
    pdf_frame.pack(fill="x", padx=PAD, pady=(12, 8))
    pdf_var = tk.StringVar(value="Belum ada file dipilih")
    tk.Label(pdf_frame, textvariable=pdf_var, fg="#334155", anchor="w", wraplength=560, justify="left").pack(fill="x", pady=(0, 6))
    btn_row = tk.Frame(pdf_frame)
    btn_row.pack(fill="x")
    def pick_pdfs():
        paths = filedialog.askopenfilenames(title="Pilih PDF TNF US (bisa banyak)", filetypes=[("PDF files", "*.pdf"), ("All", "*.*")])
        if not paths:
            return
        state["pdfs"] = [Path(p) for p in paths]
        if len(paths) == 1:
            pdf_var.set(str(paths[0]))
            dest_var.set(str(Path(paths[0]).parent))
        else:
            pdf_var.set(f"{len(paths)} file:\n" + "\n".join(paths[:4]) + ("\n..." if len(paths) > 4 else ""))
            dest_var.set(str(Path(paths[0]).parent))
        log(f"{len(paths)} PDF dipilih")
        upd()
    tk.Button(btn_row, text="Pilih PDF …", command=pick_pdfs, bg="#2563eb", fg="white", activebackground="#1d4ed8", padx=14, pady=4).pack(side="left")
    tk.Button(btn_row, text="Clear", command=lambda: (state.__setitem__("pdfs", []), pdf_var.set("Belum ada file dipilih"), upd(), log("Clear")), padx=10).pack(side="left", padx=(8, 0))
    out_frame = tk.LabelFrame(root, text="2. Output", padx=10, pady=8)
    out_frame.pack(fill="x", padx=PAD, pady=(0, 8))
    dest_row = tk.Frame(out_frame)
    dest_row.pack(fill="x", pady=(0, 8))
    tk.Label(dest_row, text="Folder:").pack(side="left")
    dest_var = tk.StringVar(value="")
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
    tk.Checkbutton(chk_row, text="XLSX (default)", variable=var_xlsx).pack(side="left", padx=(0, 16))
    tk.Checkbutton(chk_row, text="CSV", variable=var_csv).pack(side="left")
    tk.Label(chk_row, text="nama = nama PDF + .xlsx/.csv", fg="#94a3b8", font=("TkDefaultFont", 8)).pack(side="right")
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
    extract_btn = tk.Button(btn_row2, text="Extract ▶", bg="#16a34a", fg="white", activebackground="#15803d", font=tkfont.Font(weight="bold"), padx=18, pady=6, state="disabled")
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
        extract_btn.configure(state="disabled", text="Processing…")
        status_var.set("Memproses…")
        root.update()
        ok_count, errs = run_extract(pdfs, dest, var_xlsx.get(), var_csv.get(), log_fn=log)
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
                except:
                    pass
        else:
            status_var.set("Gagal — cek Log")
            messagebox.showerror("Gagal", "\n".join(errs[:5]) if errs else "Tidak ada baris")
    extract_btn.configure(command=do_extract)
    log("Pilih PDF TNF US dulu — default XLSX di folder yang sama.")
    root.mainloop()

def cli_main():
    import argparse
    p = argparse.ArgumentParser(description="Extractor TNF US — OrderRef/Qty/ISBN/Price/Discount/Amount (offline)")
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
        do_csv = args.out_csv
        do_xlsx = True
        if do_xlsx:
            out = dest / f"{pdf.stem}.xlsx"
            out.parent.mkdir(parents=True, exist_ok=True)
            write_xlsx(rows, out)
            print(f"XLSX: {out}")
        if do_csv:
            out = dest / f"{pdf.stem}.csv"
            write_csv(rows, out)
            print(f"CSV: {out}")
        return
    gui_main()

if __name__ == "__main__":
    cli_main()
