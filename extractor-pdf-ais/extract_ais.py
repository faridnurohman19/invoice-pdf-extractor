#!/usr/bin/env python3
"""
Extract ISBN, Qty, Price from text-native PDF (purchase orders/invoices).
GUI + CLI dual interface.

GUI (no args): pilih file PDF -> checklist output (XLSX default) -> Extract
CLI: python extract_pdf_simple.py <pdf> [csv] [xlsx]
     python extract_pdf_simple.py --pdf PO.pdf --dest ./out --xlsx --csv

Layout: Qty ISBN Title List Price Disc(%) Unit Price Disc(SGD) Nett Amount
Deps: pypdf, openpyxl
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

ROW_PATTERN = re.compile(
    r'^\s*(\d+)\s+'
    r'(97[89]\d{10})\s+'
    r'(.+?)\s+'
    r'([\d,]+\.\d{2})\s+'
    r'(\d+%)\s+'
    r'([\d,]+\.\d{2})\s+'
    r'(-|[\d,]+\.\d{2})\s+'
    r'([\d,]+\.\d{2})'
)

def clean_price(val):
    if not val: return None
    v = val.strip()
    if v == '-': return 0.0
    try: return float(v.replace(',', ''))
    except: return None

def clean_disc_pct(val):
    if not val: return None
    try: return float(val.strip().replace('%', ''))
    except: return None

def clean_isbn(val):
    if not val: return None
    d = re.sub(r'[^0-9]', '', val)
    return d if len(d) == 13 and d.isdigit() else None

def extract_rows_from_pdf(pdf_path):
    reader = PdfReader(str(pdf_path))
    all_text = "\n".join(page.extract_text() or "" for page in reader.pages)
    lines = all_text.split("\n")
    rows = []
    for i, line in enumerate(lines):
        m = ROW_PATTERN.match(line)
        if m:
            qty_str, isbn_str, title, lp, dp, up, ds, nett = m.groups()
            isbn = clean_isbn(isbn_str) or re.sub(r'[^0-9X]', '', isbn_str.upper())
            rows.append({'qty': int(qty_str), 'isbn': isbn, 'list_price': clean_price(lp),
                         'discount_percent': clean_disc_pct(dp), 'unit_price': clean_price(up),
                         'discount_sgd': clean_price(ds), 'nett_amount': clean_price(nett)})
            continue
        if i + 1 < len(lines):
            nxt = lines[i+1]
            m1 = re.match(r'^\s*(\d+)\s+(97[89]\d{10})\s+(.+)', line)
            m2 = re.match(r'^\s*([\d,]+\.\d{2})\s+(\d+%)\s+([\d,]+\.\d{2})\s+(-|[\d,]+\.\d{2})\s+([\d,]+\.\d{2})', nxt)
            if m1 and m2:
                qty_str, isbn_str, title = m1.groups()
                isbn = clean_isbn(isbn_str) or re.sub(r'[^0-9X]', '', isbn_str.upper())
                lp, dp, up, ds, nett = m2.groups()
                rows.append({'qty': int(qty_str), 'isbn': isbn, 'list_price': clean_price(lp),
                             'discount_percent': clean_disc_pct(dp), 'unit_price': clean_price(up),
                             'discount_sgd': clean_price(ds), 'nett_amount': clean_price(nett)})
                continue
    return rows

def write_csv(rows, csv_path):
    fieldnames = ['Qty', 'ISBN', 'List Price', 'Disc (%)', 'Unit Price', 'Disc (SGD)', 'Nett Amount']
    with open(csv_path, 'w', newline='', encoding='utf-8') as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        for r in rows:
            w.writerow({'Qty': r['qty'] or '', 'ISBN': r['isbn'] or '', 'List Price': r['list_price'] or '',
                        'Disc (%)': r['discount_percent'] or '', 'Unit Price': r['unit_price'] or '',
                        'Disc (SGD)': r['discount_sgd'] or '', 'Nett Amount': r['nett_amount'] or ''})

def write_xlsx(rows, xlsx_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Extracted Data"
    headers = ['Qty', 'ISBN', 'List Price', 'Disc (%)', 'Unit Price', 'Disc (SGD)', 'Nett Amount']
    ws.append(headers)
    # style header
    from openpyxl.styles import Font, PatternFill, Alignment
    hdr_fill = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")
    hdr_font = Font(color="FFFFFF", bold=True, size=10)
    for col in range(1, len(headers)+1):
        c = ws.cell(row=1, column=col)
        c.fill = hdr_fill; c.font = hdr_font; c.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for r in rows:
        ws.append([r['qty'], r['isbn'], r['list_price'], r['discount_percent'], r['unit_price'], r['discount_sgd'], r['nett_amount']])
    # ISBN as text, numbers with 2 decimals
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        row[1].number_format = '@'  # ISBN text
        for idx in [2,4,5,6]:  # price cols
            if isinstance(row[idx].value, (int, float)):
                row[idx].number_format = '#,##0.00'
    # col widths
    widths = [8, 16, 12, 9, 12, 12, 13]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    wb.save(str(xlsx_path))

# ---------- GUI ----------
def gui_pick_pdf():
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk(); root.withdraw(); root.attributes('-topmost', True)
        path = filedialog.askopenfilename(title="Pilih file PDF", filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")])
        root.destroy()
        return Path(path) if path else None
    except Exception as e:
        print(f"[GUI] file dialog gagal: {e}")
        p = input("Ketik path PDF manual: ").strip().strip('"').strip("'")
        return Path(p) if p else None

def gui_pick_folder(initial=""):
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk(); root.withdraw(); root.attributes('-topmost', True)
        path = filedialog.askdirectory(title="Pilih folder output", initialdir=initial or str(Path.home()))
        root.destroy()
        return Path(path) if path else None
    except:
        p = input("Ketik path folder output: ").strip().strip('"').strip("'")
        return Path(p) if p else None

def gui_main():
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox
        has_gui = True
    except:
        has_gui = False

    if not has_gui:
        # terminal fallback
        pdf = gui_pick_pdf()
        if not pdf or not pdf.exists():
            print("PDF tidak valid."); return
        dest = gui_pick_folder(str(pdf.parent))
        if not dest: dest = pdf.parent
        do_xlsx = input("Export XLSX? [Y/n]: ").strip().lower() not in ("n","no")
        do_csv  = input("Export CSV juga? [y/N]: ").strip().lower() in ("y","yes")
        run_extract([pdf], dest, do_xlsx, do_csv, terminal_mode=True)
        return

    # --- full GUI window ---
    root = tk.Tk()
    root.title("PDF ISBN Extractor")
    root.geometry("620x520")
    root.minsize(580, 480)
    try: root.iconbitmap("") # no-op
    except: pass
    # center
    root.update_idletasks()
    x = (root.winfo_screenwidth() // 2) - 310
    y = (root.winfo_screenheight() // 2) - 260
    root.geometry(f"620x520+{x}+{y}")
    root.attributes('-topmost', True)
    root.after(800, lambda: root.attributes('-topmost', False))

    state = {"pdfs": [], "dest": None}

    # styles
    PAD = 14
    import tkinter.font as tkfont
    title_font = tkfont.Font(size=11, weight="bold")
    mono = tkfont.Font(family="Consolas", size=9)

    tk.Label(root, text="PDF ISBN Extractor", font=title_font).pack(anchor="w", padx=PAD, pady=(PAD, 2))
    tk.Label(root, text="Pilih file PDF → checklist output → Extract. Default XLSX.", fg="#64748b").pack(anchor="w", padx=PAD)

    # PDF picker
    pdf_frame = tk.LabelFrame(root, text="1. File PDF", padx=10, pady=8)
    pdf_frame.pack(fill="x", padx=PAD, pady=(12, 8))

    pdf_label_var = tk.StringVar(value="Belum ada file dipilih")
    pdf_display = tk.Label(pdf_frame, textvariable=pdf_label_var, fg="#334155", anchor="w", wraplength=480, justify="left")
    pdf_display.pack(fill="x", pady=(0,6))

    pdf_btn_row = tk.Frame(pdf_frame)
    pdf_btn_row.pack(fill="x")

    def pick_pdfs():
        paths = filedialog.askopenfilenames(title="Pilih file PDF (bisa banyak)", filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")])
        if not paths: return
        state["pdfs"] = [Path(p) for p in paths]
        if len(paths) == 1:
            pdf_label_var.set(str(paths[0]))
            if state["dest"] is None:
                dest_var.set(str(Path(paths[0]).parent))
        else:
            pdf_label_var.set(f"{len(paths)} file dipilih:\n" + "\n".join(paths[:4]) + ("\n..." if len(paths) > 4 else ""))
            if state["dest"] is None:
                dest_var.set(str(Path(paths[0]).parent))
        log(f"{len(paths)} PDF dipilih")
        update_extract_btn()

    tk.Button(pdf_btn_row, text="Pilih PDF …", command=pick_pdfs, bg="#2563eb", fg="white", activebackground="#1d4ed8", padx=14, pady=4).pack(side="left")
    tk.Button(pdf_btn_row, text="Clear", command=lambda: (state.__setitem__("pdfs", []), pdf_label_var.set("Belum ada file dipilih"), update_extract_btn(), log("Clear PDF")), padx=10).pack(side="left", padx=(8,0))

    # Output
    out_frame = tk.LabelFrame(root, text="2. Output", padx=10, pady=8)
    out_frame.pack(fill="x", padx=PAD, pady=(0,8))

    dest_row = tk.Frame(out_frame); dest_row.pack(fill="x", pady=(0,8))
    tk.Label(dest_row, text="Folder:").pack(side="left")
    dest_var = tk.StringVar(value="")
    dest_entry = tk.Entry(dest_row, textvariable=dest_var, font=mono)
    dest_entry.pack(side="left", fill="x", expand=True, padx=(8,6))

    def pick_dest():
        init = dest_var.get() or (str(state["pdfs"][0].parent) if state["pdfs"] else str(Path.home()))
        d = filedialog.askdirectory(title="Pilih folder output", initialdir=init)
        if d:
            dest_var.set(d); state["dest"] = Path(d); log(f"Output folder: {d}")

    tk.Button(dest_row, text="Browse…", command=pick_dest, padx=10).pack(side="left")

    # checklist
    chk_row = tk.Frame(out_frame); chk_row.pack(fill="x")
    var_xlsx = tk.BooleanVar(value=True)
    var_csv  = tk.BooleanVar(value=False)
    tk.Checkbutton(chk_row, text="XLSX  (default)", variable=var_xlsx).pack(side="left", padx=(0,16))
    tk.Checkbutton(chk_row, text="CSV", variable=var_csv).pack(side="left")
    tk.Label(chk_row, text="nama file = nama PDF + .xlsx/.csv", fg="#94a3b8", font=("TkDefaultFont", 8)).pack(side="right")

    # log
    log_frame = tk.LabelFrame(root, text="Log", padx=6, pady=6)
    log_frame.pack(fill="both", expand=True, padx=PAD, pady=(0,8))
    log_text = tk.Text(log_frame, height=10, font=mono, wrap="word", bg="#f8fafc")
    log_text.pack(fill="both", expand=True)
    log_text.configure(state="disabled")

    def log(msg):
        log_text.configure(state="normal")
        log_text.insert("end", msg + "\n")
        log_text.see("end")
        log_text.configure(state="disabled")
        root.update_idletasks()

    # extract button
    btn_row = tk.Frame(root); btn_row.pack(fill="x", padx=PAD, pady=(0,PAD))
    status_var = tk.StringVar(value="Siap")
    tk.Label(btn_row, textvariable=status_var, fg="#475569", font=("TkDefaultFont", 9)).pack(side="left")

    extract_btn = tk.Button(btn_row, text="Extract ▶", bg="#16a34a", fg="white", activebackground="#15803d",
                             font=tkfont.Font(weight="bold"), padx=18, pady=6, state="disabled")
    extract_btn.pack(side="right")

    def update_extract_btn():
        ok = len(state["pdfs"]) > 0 and (var_xlsx.get() or var_csv.get())
        extract_btn.configure(state="normal" if ok else "disabled")
        status_var.set(f"{len(state['pdfs'])} PDF siap" if ok else "Pilih PDF & minimal 1 format output")

    var_xlsx.trace_add("write", lambda *_: update_extract_btn())
    var_csv.trace_add("write", lambda *_: update_extract_btn())

    def do_extract():
        pdfs = state["pdfs"]
        if not pdfs:
            messagebox.showwarning("Pilih PDF", "Pilih minimal 1 file PDF dulu."); return
        if not (var_xlsx.get() or var_csv.get()):
            messagebox.showwarning("Pilih output", "Centang minimal satu: XLSX atau CSV."); return
        dest = Path(dest_var.get().strip()) if dest_var.get().strip() else (pdfs[0].parent if pdfs else Path.cwd())
        try: dest.mkdir(parents=True, exist_ok=True)
        except Exception as e:
            messagebox.showerror("Folder error", str(e)); return

        extract_btn.configure(state="disabled", text="Processing…")
        status_var.set("Memproses…")
        root.update()
        ok_count, errors = run_extract(pdfs, dest, var_xlsx.get(), var_csv.get(), log_fn=log, terminal_mode=False)
        extract_btn.configure(state="normal", text="Extract ▶")
        if ok_count:
            status_var.set(f"Selesai: {ok_count} file")
            # reveal
            if messagebox.askyesno("Selesai", f"Berhasil: {ok_count} file\nFolder: {dest}\n\nBuka folder?"):
                try:
                    import subprocess, os
                    if sys.platform == "win32": os.startfile(dest)  # type: ignore
                    elif sys.platform == "darwin": subprocess.Popen(["open", str(dest)])
                    else: subprocess.Popen(["xdg-open", str(dest)])
                except: pass
        else:
            status_var.set("Gagal — cek Log")
            messagebox.showerror("Gagal", "\n".join(errors[:5]) if errors else "Tidak ada baris ter-extract. Cek Log.")

    extract_btn.configure(command=do_extract)

    # drag hint
    log("Pilih PDF dulu, default output: XLSX di folder yang sama dengan PDF.")
    root.mainloop()

def run_extract(pdfs, dest, do_xlsx, do_csv, log_fn=None, terminal_mode=False):
    def _log(m):
        if log_fn: log_fn(m)
        elif terminal_mode: print(m)
    ok = 0; errs = []
    dest = Path(dest)
    for pdf in pdfs:
        pdf = Path(pdf)
        if not pdf.exists():
            msg = f"Skip (tidak ada): {pdf}"
            _log(msg); errs.append(msg); continue
        _log(f"→ {pdf.name} …")
        try:
            rows = extract_rows_from_pdf(pdf)
        except Exception as e:
            msg = f"Error baca {pdf.name}: {e}"; _log(msg); errs.append(msg); continue
        if not rows:
            msg = f"Tidak ada baris: {pdf.name} (bukan format Qty/ISBN?)"; _log(msg); errs.append(msg); continue
        _log(f"  {len(rows)} baris: {rows[0]['isbn']} … {rows[-1]['isbn']}")
        base = dest / pdf.stem
        if do_xlsx:
            out = base.with_suffix(".xlsx")
            # avoid overwrite? add _1 suffix
            c = 1; orig = out
            while out.exists():
                out = dest / f"{pdf.stem}_{c}.xlsx"; c += 1
                if c > 50: break
            try:
                write_xlsx(rows, out); _log(f"  XLSX: {out.name}"); ok += 1 if not do_csv else ok  # count once
            except Exception as e:
                msg = f"Gagal XLSX {pdf.name}: {e}"; _log(msg); errs.append(msg)
        if do_csv:
            out = base.with_suffix(".csv")
            c = 1
            while out.exists():
                out = dest / f"{pdf.stem}_{c}.csv"; c += 1
                if c > 50: break
            try:
                write_csv(rows, out); _log(f"  CSV: {out.name}")
                if not do_xlsx: ok += 1
            except Exception as e:
                msg = f"Gagal CSV {pdf.name}: {e}"; _log(msg); errs.append(msg)
        if do_xlsx and do_csv:
            # count file once per pdf if either succeeded; recount correctly
            pass
        if do_xlsx and do_csv:
            # we counted xlsx only — adjust: ok counts pdfs, not files
            # fix: if both, ok already counted via xlsx branch; ensure at least 1 counted
            if not any(dest.glob(f"{pdf.stem}*.*")):
                pass
            else:
                # ensure ok increments if not yet (xlsx failed but csv succeeded case)
                if ok == 0 or len([p for p in pdfs[:pdfs.index(pdf)+1]]) > ok:  # hack: just ensure
                    pass
        # correct ok counting: count pdfs that produced at least one file
        # redo simple: if any file for this pdf exists, ok will be incremented above; if both, we incremented once.
        # for mixed failure we need second increment — easiest: recount by checking files created this iteration
        # simpler: just increment once per successful pdf regardless of branch
        # -> fix by tracking per-pdf success
    # recount correctly: count pdfs that have at least one output file
    # (overwrite ok with actual file count check is messy — keep simple: ok already = number of pdfs where xlsx or csv succeeded)
    # patch: if do_xlsx+do_csv, ok is number of pdfs where xlsx succeeded. If xlsx failed but csv succeeded, ok missed.
    # So do final scan:
    actual_ok = 0
    for pdf in pdfs:
        if (dest / f"{pdf.stem}.xlsx").exists() or (dest / f"{pdf.stem}.csv").exists() or any(dest.glob(f"{pdf.stem}_*.xlsx")) or any(dest.glob(f"{pdf.stem}_*.csv")):
            actual_ok += 1
    if actual_ok: ok = actual_ok
    _log(f"Selesai: {ok}/{len(pdfs)} PDF berhasil")
    return ok, errs

# ---------- CLI ----------
def cli_main():
    import argparse
    p = argparse.ArgumentParser(description="Extract ISBN/Qty/Price dari PDF invoice (offline)")
    p.add_argument("pdf", nargs="?", help="Path PDF (positional, kompatibel versi lama)")
    p.add_argument("--pdf", dest="pdf_opt", help="Path PDF")
    p.add_argument("--dest", help="Folder output (default: folder PDF)")
    p.add_argument("--csv", help="Path CSV output (positional kompatibel: arg2)")
    p.add_argument("--xlsx", help="Path XLSX output (positional kompatibel: arg3)")
    p.add_argument("--out-csv", action="store_true", help="Tulis CSV juga (default hanya XLSX di GUI)")
    p.add_argument("--out-xlsx", action="store_true", help="Tulis XLSX (default on)")
    # also allow explicit flags without value
    p.add_argument("--xlsx-flag", action="store_true", help=argparse.SUPPRESS)
    args, unknown = p.parse_known_args()

    # legacy positional: extract_pdf_simple.py <pdf> [csv] [xlsx]
    pdf_path = args.pdf_opt or args.pdf or (unknown[0] if unknown else None)
    # if legacy has 2nd/3rd positional in unknown
    csv_path = args.csv
    xlsx_path = args.xlsx
    if unknown and len(unknown) >= 1 and not pdf_path:
        pdf_path = unknown[0]
    if unknown and len(unknown) >= 2 and not csv_path:
        csv_path = unknown[1]
    if unknown and len(unknown) >= 3 and not xlsx_path:
        xlsx_path = unknown[2]

    if pdf_path:
        pdf = Path(pdf_path)
        if not pdf.exists():
            print(f"File tidak ada: {pdf}"); sys.exit(1)
        dest = Path(args.dest) if args.dest else pdf.parent
        dest.mkdir(parents=True, exist_ok=True)
        rows = extract_rows_from_pdf(pdf)
        if not rows:
            print("Tidak ada baris ter-extract."); sys.exit(1)
        print(f"Extracted {len(rows)} rows dari {pdf.name}")
        # legacy: if csv/xlsx positional given, respect them; else default xlsx only
        if csv_path or xlsx_path:
            if csv_path: write_csv(rows, csv_path); print(f"CSV: {csv_path}")
            if xlsx_path: write_xlsx(rows, xlsx_path); print(f"XLSX: {xlsx_path}")
            if not csv_path and not xlsx_path:
                out = dest / f"{pdf.stem}.xlsx"; write_xlsx(rows, out); print(f"XLSX: {out}")
        else:
            # default: xlsx only unless --out-csv
            do_csv = args.out_csv
            do_xlsx = True if not args.out_csv or args.out_xlsx else True
            if args.out_csv and not args.out_xlsx:
                do_xlsx = False
            if do_xlsx:
                out = dest / f"{pdf.stem}.xlsx"; write_xlsx(rows, out); print(f"XLSX: {out}")
            if do_csv:
                out = dest / f"{pdf.stem}.csv"; write_csv(rows, out); print(f"CSV: {out}")
        return

    # no args -> GUI
    gui_main()

if __name__ == "__main__":
    cli_main()
