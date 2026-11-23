# Shipment Parent Folder Copier

Copy **parent folder** dari file Shipment ID yang ditemukan — bukan folder ID-nya saja.

## Struktur

```
shipment-parent-copier/
├── shipment_copier.py      # script utama (GUI + CLI)
├── shipment_copier.pyw     # variant windowed (tanpa console) untuk Windows
├── examples/               # taruh contoh folder/ID di sini kalau mau test
├── archive/                # versi lama kalau ada
└── README.md
```

Asal: `~/.hermes/profiles/kerja/shipment_copier.py` (canonical sekarang pindah ke sini).

## Cara pakai

### GUI (default, double-click / tanpa argumen)
```bash
python shipment_copier.py
# atau di Windows:
python shipment_copier.pyw
```
1. Pilih **TARGET FOLDER** (sumber search, recursive)
2. Pilih **DESTINATION FOLDER** (hasil copy)
3. Paste Shipment IDs — **1 ID per baris** (dari Excel juga bisa), koma juga didukung:
```
FBA19NKDTWD8
FBA123
Shipment ID 2
```

### CLI
```bash
# koma / multiline
python shipment_copier.py --source "D:/Folder A" --dest "D:/Hasil Copy" --ids "FBA123,FBA456"
python shipment_copier.py --source "/path/a" --dest "/path/b" --ids "FBA123
FBA456"

# dari file (1 ID per baris)
python shipment_copier.py --source "D:/Folder A" --dest "D:/Hasil" --ids-file ids.txt
```

## Logic

- `find_shipment_parents(root, id)` → `os.walk` + `id.lower() in fname.lower()` (substring, case-insensitive) → `sorted(set(parent))`
- `copy_parent_folder(parent, dest)` → `dest / parent.name`, **SKIP kalau sudah ada** (tidak pernah overwrite) → `shutil.copytree`
- Dedup IDs preserve order, split hanya di `[,;\n]` (spasi di dalam ID tetap utuh).

## Catatan

- OneDrive path dengan spasi aman (pakai `Path`).
- Kalau mau balikin ke `kerja/`, file asli masih ada di `~/.hermes/profiles/kerja/` — tapi ke depan edit yang di sini.
