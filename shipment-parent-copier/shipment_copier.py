#!/usr/bin/env python3
"""
Shipment Parent Folder Copier
------------------------------
Workflow sesuai request Farid:
1. Input Shipment ID (bisa banyak, loop)
2. Pilih target folder untuk search
3. Search shipment ID di dalam target folder (recursive)
   Struktur contoh: Folder A / Folder A2 / Shipment ID 2
   -> Jika ketemu folder "Shipment ID 2", yang di-copy adalah parent-nya: "Folder A2" seutuhnya
4. Copy parent folder ke destination folder
5. Loop untuk shipment ID berikutnya

Usage:
  Interactive GUI (default):  python shipment_copier.py
  CLI:                        python shipment_copier.py --source "D:/Folder A" --dest "D:/Hasil Copy" --ids "FBA123,FBA456"  (koma atau per-baris)
  CLI file:                     python shipment_copier.py --source "D:/Folder A" --dest "D:/Hasil" --ids-file ids.txt  (1 ID per baris)
  CLI single ID:              python shipment_copier.py --source "/path/a" --dest "/path/b" --ids "FBA123"

Author: Hermes for Farid
"""

import argparse
import shutil
import sys
import os
from pathlib import Path

# --- Core logic ---

def find_shipment_parents(search_root: Path, shipment_id: str):
    """
    Cari FILE yang namanya == shipment_id (tanpa ekstensi, case-insensitive)
    di dalam search_root (recursive).
    Return list of parent folder Path (unique) — parent dari file tersebut.
    Contoh: FBA19NKDTWD8.pdf di Folder A/Folder A2/ -> return Folder A/Folder A2
    """
    search_root = Path(search_root)
    shipment_id_clean = shipment_id.strip()
    if not shipment_id_clean:
        return []

    shipment_lower = shipment_id_clean.lower()
    parents = set()

    for dirpath, dirnames, filenames in os.walk(search_root):
        for fname in filenames:
            # substring match: jika shipment_id ada di dalam nama file (tanpa peduli ekstensi)
            # contoh: FBA19NKDTWD8 cocok dengan FBA19NKDTWD8.pdf, FBA19NKDTWD8_invoice.pdf, dll
            if shipment_lower in fname.lower():
                parents.add(Path(dirpath))

    return sorted(parents)

def copy_parent_folder(parent_path: Path, dest_root: Path):
    """
    Copy seluruh parent folder ke dest_root / parent_name
    Return (success: bool, dest_path: Path, message: str)
    """
    parent_path = Path(parent_path)
    dest_root = Path(dest_root)
    dest_path = dest_root / parent_path.name

    if dest_path.exists():
        return False, dest_path, f"SKIP: Tujuan sudah ada -> {dest_path} (parent '{parent_path.name}' sudah ada di destination, skip agar tidak overwrite)"

    try:
        shutil.copytree(parent_path, dest_path)
        return True, dest_path, f"OK: {parent_path} -> {dest_path}"
    except Exception as e:
        return False, dest_path, f"ERROR: gagal copy {parent_path} -> {dest_path} | {e}"


# --- GUI helpers ---

def gui_pick_folder(title="Pilih Folder"):
    """Buka dialog pilih folder, fallback ke input manual jika tkinter tidak ada/headless."""
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes('-topmost', True)
        path = filedialog.askdirectory(title=title)
        root.destroy()
        if path:
            return Path(path)
        return None
    except Exception as e:
        print(f"[GUI fallback] Tidak bisa buka file dialog: {e}")
        manual = input(f"{title} - ketik path manual (atau kosongkan untuk batal): ").strip().strip('"').strip("'")
        if manual:
            return Path(manual)
        return None


def gui_main():
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox
        has_gui = True
    except:
        has_gui = False

    print("="*60)
    print(" SHIPMENT PARENT FOLDER COPIER")
    print("="*60)

    # 1. Pilih source folder
    print("\n[1] Pilih TARGET FOLDER (folder sumber untuk search shipment ID)")
    if has_gui:
        source = gui_pick_folder("1. Pilih TARGET FOLDER (sumber search)")
    else:
        _p = input("Ketik path TARGET FOLDER: ").strip().strip('"').strip("'")
        source = Path(_p) if _p else None

    if not source or not Path(source).exists():
        print("❌ Target folder tidak valid / dibatalkan. Keluar.")
        return
    source = Path(source)
    print(f" -> Source: {source}")

    # 2. Pilih destination folder
    print("\n[2] Pilih DESTINATION FOLDER (tempat hasil copy)")
    if has_gui:
        dest = gui_pick_folder("2. Pilih DESTINATION FOLDER (hasil copy)")
    else:
        _p = input("Ketik path DESTINATION FOLDER: ").strip().strip('"').strip("'")
        dest = Path(_p) if _p else None

    if not dest:
        print("❌ Destination dibatalkan. Keluar.")
        return
    dest = Path(dest)
    dest.mkdir(parents=True, exist_ok=True)
    print(f" -> Destination: {dest}")

    # 3. Input Shipment IDs - per line, seamless
    print("\n[3] Input Shipment ID - 1 ID per baris (paste list juga bisa)")
    print("    Contoh per baris:")
    print("      Shipment ID 2")
    print("      Shipment ID 3")
    print("      FBA123")
    print("    Koma juga tetap didukung: FBA123, FBA456")
    print("-"*60)

    ids = []

    if has_gui:
        # Custom multiline dialog: Text area biar bisa paste per-line
        import tkinter as tk

        result = {"text": None, "cancelled": True}

        dlg = tk.Tk()
        dlg.title("Input Shipment IDs — 1 per baris")
        dlg.geometry("520x420")
        # center
        dlg.update_idletasks()
        x = (dlg.winfo_screenwidth() // 2) - (520 // 2)
        y = (dlg.winfo_screenheight() // 2) - (420 // 2)
        dlg.geometry(f"520x420+{x}+{y}")
        dlg.attributes('-topmost', True)

        tk.Label(dlg, text="Tempel / ketik Shipment ID, 1 ID per baris:", anchor="w").pack(fill="x", padx=12, pady=(12,4))
        tk.Label(dlg, text="Contoh: Shipment ID 2  (koma juga bisa: FBA1, FBA2)", fg="gray", anchor="w").pack(fill="x", padx=12)

        txt = tk.Text(dlg, height=14, wrap="none", font=("Consolas", 10))
        txt.pack(fill="both", expand=True, padx=12, pady=8)
        txt.focus_set()

        # placeholder
        placeholder = "Shipment ID 2\nShipment ID 3\nFBA123"
        txt.insert("1.0", placeholder)
        txt.configure(fg="gray")
        def on_focus_in(e):
            if txt.get("1.0", "end-1c") == placeholder:
                txt.delete("1.0", "end")
                txt.configure(fg="black")
        def on_focus_out(e):
            if not txt.get("1.0", "end-1c").strip():
                txt.insert("1.0", placeholder)
                txt.configure(fg="gray")
        txt.bind("<FocusIn>", on_focus_in)
        txt.bind("<FocusOut>", on_focus_out)

        btn_row = tk.Frame(dlg)
        btn_row.pack(fill="x", padx=12, pady=(0,12))

        def do_ok():
            raw = txt.get("1.0", "end-1c")
            if raw.strip() == placeholder:
                raw = ""
            result["text"] = raw
            result["cancelled"] = False
            dlg.destroy()

        def do_cancel():
            result["cancelled"] = True
            dlg.destroy()

        tk.Button(btn_row, text="Batal", width=12, command=do_cancel).pack(side="right", padx=(8,0))
        tk.Button(btn_row, text="Cari & Copy  ▶", width=16, bg="#2563eb", fg="white", activebackground="#1d4ed8", command=do_ok).pack(side="right")

        # Enter = OK (Ctrl+Enter juga), Esc = Cancel
        dlg.bind("<Control-Return>", lambda e: do_ok())
        dlg.bind("<Escape>", lambda e: do_cancel())
        dlg.protocol("WM_DELETE_WINDOW", do_cancel)

        dlg.mainloop()

        if result["cancelled"] or result["text"] is None or not result["text"].strip():
            print("Dibatalkan / tidak ada ID. Keluar.")
            return

        raw_text = result["text"]
        # Parse: per baris = 1 ID, koma/semicolon di dalam baris juga di-split tapi spasi tetap utuh
        import re as _re
        for line in raw_text.splitlines():
            line = line.strip()
            if not line:
                continue
            # split koma/semicolon saja, jangan split spasi
            parts = _re.split(r'[;,]+', line)
            for part in parts:
                part = part.strip()
                if part:
                    ids.append(part)
    else:
        # Terminal fallback: multi-line input, akhiri dengan baris kosong (enter 2x) atau ketik 'done'
        print("Ketik Shipment ID per baris, akhiri dengan baris kosong (Enter 2x) atau ketik 'done':")
        lines = []
        while True:
            try:
                line = input()
            except EOFError:
                break
            if line.strip().lower() == "done":
                break
            if line.strip() == "" and lines and lines[-1] == "":
                break
            # baris kosong tunggal = selesai jika sudah ada input
            if line.strip() == "" and lines:
                # cek apakah user hanya tekan enter kosong -> selesai
                # butuh 1 enter kosong saja cukup kalau sudah ada isi
                break
            if line.strip() == "" and not lines:
                break
            # Simpan; handle koma di dalam baris
            stripped = line.strip()
            if stripped:
                import re as _re
                parts = _re.split(r'[;,]+', stripped)
                for part in parts:
                    part = part.strip()
                    if part:
                        lines.append(part)
            # Untuk input interaktif per-line tanpa paste, langsung proses per enter?
            # Kita kumpulkan dulu, loop preview tiap line biar user lihat
        ids = lines

    if not ids:
        print("❌ Tidak ada Shipment ID diinput.")
        return

    # Deduplicate sambil jaga urutan
    seen = set()
    uniq_ids = []
    for i in ids:
        low = i.lower()
        if low not in seen:
            seen.add(low)
            uniq_ids.append(i)
    ids = uniq_ids

    print(f"\nAkan proses {len(ids)} ID: {ids}")
    print("-"*60)

    copied_count = 0
    not_found = []
    skipped = []

    for shipment_id in ids:
        print(f"\n🔍 Searching: '{shipment_id}' di {source} ...")
        parents = find_shipment_parents(source, shipment_id)

        if not parents:
            print(f"   ❌ Tidak ketemu folder shipment '{shipment_id}' di dalam {source}")
            not_found.append(shipment_id)
            continue

        print(f"   Ditemukan {len(parents)} parent folder:")
        for par in parents:
            print(f"     - Parent: {par}  (akan di-copy seutuhnya)")

        for par in parents:
            ok, dest_path, msg = copy_parent_folder(par, dest)
            print(f"   {'✅' if ok else '⚠️'} {msg}")
            if ok:
                copied_count += 1
            elif "SKIP" in msg:
                skipped.append(str(par))

    # Summary
    print("\n" + "="*60)
    print(" RINGKASAN")
    print("="*60)
    print(f" Berhasil copy : {copied_count} folder")
    if skipped:
        print(f" Skipped (sudah ada): {len(skipped)}")
        for s in skipped: print(f"  - {s}")
    if not_found:
        print(f" Tidak ditemukan: {len(not_found)}")
        for s in not_found: print(f"  - {s}")
    print(f" Destination: {dest}")
    print("="*60)

    if has_gui:
        try:
            from tkinter import messagebox
            messagebox.showinfo("Selesai", f"Berhasil copy: {copied_count} folder\nTidak ditemukan: {len(not_found)}\nSkipped: {len(skipped)}\n\nDestination:\n{dest}")
        except: pass

def cli_main(source, dest, ids_str, ids_file=None):
    source = Path(source)
    dest = Path(dest)
    if not source.exists():
        print(f"❌ Source tidak ada: {source}")
        sys.exit(1)
    dest.mkdir(parents=True, exist_ok=True)

    import re as _re
    ids = []

    def add_raw(raw):
        for line in raw.splitlines():
            line = line.strip()
            if not line:
                continue
            parts = _re.split(r'[;,]+', line)
            for part in parts:
                part = part.strip()
                if part:
                    ids.append(part)

    if ids_file:
        fp = Path(ids_file)
        if not fp.exists():
            print(f"❌ ids-file tidak ada: {fp}")
            sys.exit(1)
        add_raw(fp.read_text(encoding="utf-8", errors="ignore"))

    if ids_str:
        add_raw(ids_str)

    # dedup preserve order
    seen = set()
    uniq = []
    for i in ids:
        low = i.lower()
        if low not in seen:
            seen.add(low)
            uniq.append(i)
    ids = uniq

    if not ids:
        print("❌ Tidak ada shipment ID")
        sys.exit(1)

    print(f"Source: {source}")
    print(f"Dest  : {dest}")
    print(f"IDs   : {ids}")
    print("-"*60)

    for shipment_id in ids:
        print(f"\n🔍 Searching: '{shipment_id}' ...")
        parents = find_shipment_parents(source, shipment_id)
        if not parents:
            print(f"   ❌ Tidak ketemu: {shipment_id}")
            continue
        for par in parents:
            print(f"   Parent: {par}")
            ok, dest_path, msg = copy_parent_folder(par, dest)
            print(f"   {'✅' if ok else '⚠️'} {msg}")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Copy parent folder dari shipment ID")
    parser.add_argument("--source", help="Target folder untuk search")
    parser.add_argument("--dest", help="Destination folder")
    parser.add_argument("--ids", help="Shipment IDs — 1 per baris atau pisah koma. Contoh: 'FBA1\\nFBA2' atau 'FBA1,FBA2'")
    parser.add_argument("--ids-file", help="File txt berisi daftar shipment IDs, 1 per baris")
    args = parser.parse_args()

    if args.source and args.dest and (args.ids or args.ids_file):
        cli_main(args.source, args.dest, args.ids, args.ids_file)
    elif args.source or args.dest or args.ids or args.ids_file:
        parser.print_help()
        print("\nContoh CLI:")
        print('  python shipment_copier.py --source "D:/Folder A" --dest "D:/Hasil" --ids "FBA001,FBA002"')
        print('  python shipment_copier.py --source "D:/Folder A" --dest "D:/Hasil" --ids-file ids.txt  (1 ID per baris)')
        print('  printf "Shipment ID 2\\nShipment ID 3" | python shipment_copier.py --source "D:/Folder A" --dest "D:/Hasil" --ids "$(cat ids.txt)"')
    else:
        gui_main()
