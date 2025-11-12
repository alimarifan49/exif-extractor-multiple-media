import os
import time
import traceback
import subprocess
import json
import sys
from pathlib import Path
import pandas as pd
from PIL import Image
import exifread
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading
import shutil

# hanya gambar (video dipisahkan)
IMAGE_EXTS = {'.jpg', '.jpeg', '.png', '.tif', '.tiff',
              '.heic', '.bmp', '.gif', '.webp', '.raw'}
VIDEO_EXTS = {'.mov', '.mp4'}

# kolom inti yang urutannya tetap di depan
CORE_COLUMNS = [
    'no',
    'GAMBAR/VIDEO',
    'lokasi file',
    'nama file',
    'date modified',
    'date created',
    'ukuran file (bytes)',
    'resolusi width',
    'resolusi height',
    'format',
    'Make',
    'Model'
]

def dms_to_decimal(dms_str):
    try:
        parts = dms_str.replace(" deg","").replace("\"","").replace("'","").split()
        if len(parts) < 4:
            return None
        deg, minute, sec, hemi = parts
        deg, minute, sec = float(deg), float(minute), float(sec)
        decimal = deg + (minute / 60.0) + (sec / 3600.0)
        if hemi in ['S','W']:
            decimal = -decimal
        return round(decimal, 8)
    except Exception:
        return None

def extract_with_exiftool(file):
    """Ekstrak metadata lengkap pakai exiftool (format JSON)"""
    try:
        creationflags = subprocess.CREATE_NO_WINDOW if sys.platform.startswith("win") else 0
        result = subprocess.run(
            ["exiftool", "-json", file],
            capture_output=True,
            text=True,
            creationflags=creationflags
        )
        if result.returncode == 0 and result.stdout.strip():
            data = json.loads(result.stdout)
            if isinstance(data, list) and data:
                return data[0]
    except Exception:
        pass
    return {}

def extract_with_exifread(file):
    """Fallback jika exiftool tidak ada"""
    data = {}
    try:
        with open(file, 'rb') as fh:
            tags = exifread.process_file(fh, details=False)
        if tags:
            data['DateTimeOriginal'] = str(tags.get('EXIF DateTimeOriginal', ''))
            data['ISO'] = str(tags.get('EXIF ISOSpeedRatings', ''))
            data['ExposureTime'] = str(tags.get('EXIF ExposureTime', ''))
            data['FNumber'] = str(tags.get('EXIF FNumber', ''))
            data['Model'] = str(tags.get('Image Model', ''))
            data['Make'] = str(tags.get('Image Make', ''))
            gps_lat = str(tags.get('GPS GPSLatitude', ''))
            gps_lon = str(tags.get('GPS GPSLongitude', ''))
            if gps_lat:
                data['GPSLatitudeDecimal'] = dms_to_decimal(gps_lat)
                data['GPSLatitude(DMS)'] = gps_lat
            if gps_lon:
                data['GPSLongitudeDecimal'] = dms_to_decimal(gps_lon)
                data['GPSLongitude(DMS)'] = gps_lon
    except Exception:
        pass
    return data

def sanitize_value(v):
    """Ubah nilai ke string aman"""
    try:
        if v is None:
            return ""
        if isinstance(v, (list, dict)):
            return json.dumps(v, ensure_ascii=False)
        if isinstance(v, (pd.Timestamp, )):
            return str(v.to_pydatetime())
        return str(v)
    except Exception:
        return str(v)

def sanitize_metadata(exif):
    """Ubah semua nilai metadata jadi string aman untuk Excel"""
    return {k: sanitize_value(v) for k, v in exif.items()}

def process_folder(folder, out_xlsx, progress_callback=None):
    rows = []
    files = [os.path.join(dp, f) for dp, _, fn in os.walk(folder)
             for f in fn if Path(f).suffix.lower() in IMAGE_EXTS.union(VIDEO_EXTS)]
    total = len(files)
    start_time = time.time()
    use_exiftool = shutil.which("exiftool") is not None

    all_keys = set()

    for i, f in enumerate(files, start=1):
        try:
            p = Path(f)
            stat = p.stat()
            size_bytes = stat.st_size
            modified = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(stat.st_mtime))
            created = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(stat.st_ctime))
            width = height = None
            fmt = None

            if p.suffix.lower() in IMAGE_EXTS:
                try:
                    with Image.open(f) as im:
                        width, height = im.size
                        fmt = im.format
                except Exception:
                    pass

            if use_exiftool:
                exif = extract_with_exiftool(f)
            else:
                exif = extract_with_exifread(f)

            exif = sanitize_metadata(exif)

            row = {
                'no': i,
                'GAMBAR/VIDEO': p.name,
                'lokasi file': str(p.parent),
                'nama file': p.name,
                'date modified': modified,
                'date created': created,
                'ukuran file (bytes)': size_bytes,
                'resolusi width': width if width else "",
                'resolusi height': height if height else "",
                'format': fmt if fmt else p.suffix.lower().strip('.'),
                'Make': exif.get('Make', ''),
                'Model': exif.get('Model', '')
            }
            row.update(exif)

            all_keys.update(row.keys())
            rows.append(row)

        except Exception as e:
            rows.append({
                'no': i,
                'GAMBAR/VIDEO': Path(f).name,
                'lokasi file': str(Path(f).parent),
                'error': str(e)
            })
            all_keys.update(['no','GAMBAR/VIDEO','lokasi file','error'])

        if progress_callback:
            elapsed = time.time() - start_time
            remaining = (elapsed / i) * (total - i) if i > 0 else 0
            progress_callback(i, total, remaining)

    if not rows:
        raise ValueError("Tidak ada file ditemukan di folder")

    df = pd.DataFrame(rows)

    # urutkan kolom
    metadata_cols = [c for c in df.columns if c not in CORE_COLUMNS]
    final_cols = CORE_COLUMNS + sorted(metadata_cols)
    df = df.reindex(columns=final_cols, fill_value="")

    # 🔑 fix: pastikan semua nilai aman untuk Excel
    for col in df.columns:
        if col not in CORE_COLUMNS:
            df[col] = df[col].astype(str)

    df.to_excel(out_xlsx, index=False, engine="openpyxl")

# --- GUI helpers ---
def choose_folder(entry_folder, entry_output):
    folder = filedialog.askdirectory(title="Pilih folder yang berisi gambar/video")
    if folder:
        entry_folder.delete(0, tk.END)
        entry_folder.insert(0, folder)
        entry_output.delete(0, tk.END)
        entry_output.insert(0, str(Path(folder) / "hasildata.xlsx"))

def choose_output(entry_output):
    path = filedialog.asksaveasfilename(
        title="Simpan hasil sebagai (.xlsx)",
        defaultextension=".xlsx",
        initialfile=os.path.basename(entry_output.get()),
        filetypes=[("Excel files", "*.xlsx")]
    )
    if path:
        entry_output.delete(0, tk.END)
        entry_output.insert(0, path)

def start_threaded_process(entry_folder, entry_output, progress_var, status_label, btn_start):
    folder = entry_folder.get()
    out_xlsx = entry_output.get()
    if not folder or not Path(folder).exists():
        messagebox.showerror("Error", "Folder tidak valid")
        return
    if not out_xlsx:
        messagebox.showerror("Error", "Lokasi output tidak valid")
        return

    def progress_callback(i, total, remaining_sec):
        progress = (i / total) * 100
        progress_var.set(progress)
        remaining_str = f"{int(remaining_sec // 60)}m {int(remaining_sec % 60)}s"
        status_label.config(text=f"Memproses {i}/{total} file... Sisa waktu: {remaining_str}")

    def run_process():
        btn_start.config(state=tk.DISABLED)
        try:
            process_folder(folder, out_xlsx, progress_callback)
            status_label.config(text="Selesai")
            progress_var.set(100)
            messagebox.showinfo("Selesai", f"Selesai membuat file: {out_xlsx}")
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("Error", str(e))
        finally:
            btn_start.config(state=tk.NORMAL)

    threading.Thread(target=run_process, daemon=True).start()

# --- GUI ---
root = tk.Tk()
root.title("Multiple ExifData EXTRACTOR")
root.geometry("500x320")
root.resizable(False, False)

menubar = tk.Menu(root)
root.config(menu=menubar)
helpmenu = tk.Menu(menubar, tearoff=0)
helpmenu.add_command(label="About", command=lambda: messagebox.showinfo(
    "About", "Develop by broaliDev, Donation only accept crypto"))
menubar.add_cascade(label="Help", menu=helpmenu)

tk.Label(root, text="Folder Sumber:").pack(pady=(10, 0))
entry_folder = tk.Entry(root, width=60)
entry_folder.pack(pady=5)
btn_folder = tk.Button(root, text="Pilih Folder",
                       command=lambda: choose_folder(entry_folder, entry_output))
btn_folder.pack(pady=5)

tk.Label(root, text="Lokasi Output:").pack(pady=(10, 0))
entry_output = tk.Entry(root, width=60)
entry_output.pack(pady=5)
btn_output = tk.Button(root, text="Pilih Lokasi Output",
                       command=lambda: choose_output(entry_output))
btn_output.pack(pady=5)

progress_var = tk.DoubleVar()
progress_bar = ttk.Progressbar(root, orient="horizontal",
                               length=450, mode="determinate", variable=progress_var)
progress_bar.pack(pady=5)

status_label = tk.Label(root, text="Menunggu...")
status_label.pack(pady=5)

btn_start = tk.Button(root, text="Proses", width=20, height=2,
                      command=lambda: start_threaded_process(entry_folder, entry_output,
                                                            progress_var, status_label, btn_start))
btn_start.pack(pady=10)

root.mainloop()
