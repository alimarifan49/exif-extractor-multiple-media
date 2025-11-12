# extract_to_excel.py
import os
import sys
import shutil
import subprocess
import tempfile
import traceback
from pathlib import Path
from tkinter import Tk, filedialog, messagebox, simpledialog
import pandas as pd
from tqdm import tqdm

# Fallback libraries
from PIL import Image
import exifread

IMAGE_EXTS = {'.jpg','.jpeg','.png','.tif','.tiff','.heic','.bmp','.gif','.webp','raw'}

def choose_folder():
    root = Tk()
    root.withdraw()
    folder = filedialog.askdirectory(title="Pilih folder yang berisi gambar (akan dicari ke subfolder)")
    root.destroy()
    return folder

def choose_output(default_name="hasildata.xlsx"):
    root = Tk()
    root.withdraw()
    outfile = filedialog.asksaveasfilename(title="Simpan hasil sebagai (.xlsx)", defaultextension=".xlsx",
                                           initialfile=default_name, filetypes=[("Excel files","*.xlsx")])
    root.destroy()
    return outfile

def has_images(folder):
    for dirpath, dirnames, filenames in os.walk(folder):
        for fn in filenames:
            if Path(fn).suffix.lower() in IMAGE_EXTS:
                return True
    return False

def run_exiftool_to_csv(exiftool_cmd, folder, out_csv_path):
    """
    Run exiftool to export all metadata recursively to a CSV file.
    Uses flags: -a -G1 -s -csv -r
    """
    cmd = [exiftool_cmd, "-a", "-G1", "-s", "-csv", "-r", str(folder)]
    # write output to file (safer for large datasets)
    with open(out_csv_path, "w", encoding="utf-8", errors="replace") as outf:
        proc = subprocess.Popen(cmd, stdout=outf, stderr=subprocess.PIPE, universal_newlines=True)
        _, stderr = proc.communicate()
    return proc.returncode, stderr

def fallback_python_extract(folder, out_xlsx):
    """
    A simple fallback that enumerates images and extracts common fields using Pillow/exifread.
    This is less complete than ExifTool but better than nothing.
    """
    rows = []
    files = []
    for dirpath, dirnames, filenames in os.walk(folder):
        for fn in filenames:
            if Path(fn).suffix.lower() in IMAGE_EXTS:
                files.append(os.path.join(dirpath, fn))
    total = len(files)
    for i, f in enumerate(tqdm(files, desc="Processing (fallback)")):
        try:
            p = Path(f)
            stat = p.stat()
            # basic info
            size_bytes = stat.st_size
            modified = pd.to_datetime(stat.st_mtime, unit='s')
            created = pd.to_datetime(stat.st_ctime, unit='s')
            width = height = None
            fmt = None
            try:
                with Image.open(f) as im:
                    width, height = im.size
                    fmt = im.format
            except Exception:
                pass
            # exifread
            exif = {}
            try:
                with open(f, 'rb') as fh:
                    tags = exifread.process_file(fh, details=False)
                if tags:
                    exif['DateTimeOriginal'] = str(tags.get('EXIF DateTimeOriginal',''))
                    exif['ISO'] = str(tags.get('EXIF ISOSpeedRatings',''))
                    exif['ExposureTime'] = str(tags.get('EXIF ExposureTime',''))
                    exif['FNumber'] = str(tags.get('EXIF FNumber',''))
                    exif['CameraModel'] = str(tags.get('Image Model',''))
                    exif['CameraMake'] = str(tags.get('Image Make',''))
            except Exception:
                pass
            row = {
                'no': i+1,
                'GAMBAR': p.name,
                'lokasi file': str(p.parent),
                'nama file': p.name,
                'date modified': str(modified),
                'date created': str(created),
                'ukuran file (bytes)': size_bytes,
                'resolusi width': width,
                'resolusi height': height,
                'format gambar': fmt,
                'ISO': exif.get('ISO',''),
                'ExposureTime': exif.get('ExposureTime',''),
                'FNumber': exif.get('FNumber',''),
                'DateTimeOriginal': exif.get('DateTimeOriginal',''),
                'CameraMake': exif.get('CameraMake',''),
                'CameraModel': exif.get('CameraModel',''),
            }
            rows.append(row)
        except Exception as e:
            rows.append({'no': i+1, 'GAMBAR': Path(f).name, 'lokasi file': str(Path(f).parent), 'error': str(e)})
    df = pd.DataFrame(rows)
    df.to_excel(out_xlsx, index=False)
    return True, None

def main():
    try:
        folder = choose_folder()
        if not folder:
            print("Tidak ada folder dipilih. Keluar.")
            return
        folder = Path(folder)
        if not folder.exists():
            messagebox.showerror("Error", f"Folder tidak ditemukan: {folder}")
            return
        if not has_images(folder):
            messagebox.showinfo("Info", "Tidak ditemukan file gambar di folder tersebut.")
            return

        out_xlsx = choose_output("hasildata.xlsx")
        if not out_xlsx:
            print("Output tidak dipilih. Keluar.")
            return

        # check exiftool
        exiftool_cmd = shutil.which("exiftool")
        if exiftool_cmd:
            # use exiftool (recommended)
            # create temp csv file
            tmp_dir = tempfile.gettempdir()
            tmp_csv = os.path.join(tmp_dir, f"exiftool_export_tmp_{os.getpid()}.csv")
            messagebox.showinfo("Mulai", "ExifTool ditemukan. Proses mengekstrak metadata (bisa beberapa menit untuk 17k file).")
            returncode, stderr = run_exiftool_to_csv(exiftool_cmd, folder, tmp_csv)
            if returncode != 0:
                # warn but try to continue if file created
                if not os.path.exists(tmp_csv):
                    messagebox.showerror("ExifTool error", f"ExifTool gagal menjalankan.\n{stderr}")
                    return
                else:
                    messagebox.showwarning("Perhatian", f"ExifTool selesai dengan pesan:\n{stderr}\nMelanjutkan konversi CSV->Excel.")
            # read csv into pandas (may be large)
            # Use low_memory=False to avoid mixed types issues
            df = pd.read_csv(tmp_csv, low_memory=False, encoding='utf-8', keep_default_na=False)
            # Add file system attributes (size, created, modified) if not present or to ensure consistent columns
            # We'll try to add/overwrite 'FileModifyDate','FileCreateDate','Directory','FileName','FileSize'
            # Compute 'no' column
            df.insert(0, 'no', range(1, len(df) + 1))
            # Try to ensure key columns exist
            # Save to Excel
            df.to_excel(out_xlsx, index=False)
            # remove temp csv
            try:
                os.remove(tmp_csv)
            except Exception:
                pass
            messagebox.showinfo("Selesai", f"Selesai mengekspor {len(df)} baris.\nFile output: {out_xlsx}")
            return
        else:
            # fallback
            proceed = messagebox.askyesno("ExifTool tidak ditemukan",
                                          "ExifTool tidak ditemukan di PATH.\nSkrip akan menggunakan metode fallback (kurang lengkap).\nLanjutkan?")
            if not proceed:
                messagebox.showinfo("Batal", "Silakan install ExifTool untuk hasil metadata lengkap.")
                return
            ok, err = fallback_python_extract(folder, out_xlsx)
            if ok:
                messagebox.showinfo("Selesai", f"Selesai membuat file: {out_xlsx}")
            else:
                messagebox.showerror("Error", f"Gagal saat ekstraksi: {err}")
    except Exception as e:
        traceback.print_exc()
        messagebox.showerror("Error tak terduga", str(e))

if __name__ == "__main__":
    main()
