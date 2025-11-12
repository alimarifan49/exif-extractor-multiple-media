# exporttojson_gui_full.py
import os
import json
import base64
import traceback
from pathlib import Path
from tkinter import Tk, filedialog, messagebox, Label, StringVar, DoubleVar
from tkinter import ttk
from PIL import Image
import exifread

IMAGE_EXTS = {
    '.jpg', '.jpeg', '.png', '.tif', '.tiff',
    '.heic', '.bmp', '.gif', '.webp', '.raw'
}

def choose_folder():
    root = Tk()
    root.withdraw()
    folder = filedialog.askdirectory(title="Pilih folder berisi gambar (subfolder juga akan diproses)")
    root.destroy()
    return folder

def choose_output(default_name="hasildata.json"):
    root = Tk()
    root.withdraw()
    outfile = filedialog.asksaveasfilename(
        title="Simpan hasil sebagai (.json)",
        defaultextension=".json",
        initialfile=default_name,
        filetypes=[("JSON files","*.json")]
    )
    root.destroy()
    return outfile

def encode_binary(value):
    try:
        return base64.b64encode(value).decode('utf-8')
    except Exception:
        return str(value)

def get_exif_data(image_path):
    metadata = {}
    # Info dasar dari PIL
    try:
        with Image.open(image_path) as img:
            metadata["Format"] = img.format
            metadata["Mode"] = img.mode
            metadata["Image Width"], metadata["Image Height"] = img.size
    except Exception:
        pass

    # Semua EXIF dengan exifread
    try:
        with open(image_path, "rb") as f:
            tags = exifread.process_file(f, details=True, strict=True)
            for tag, value in tags.items():
                # jika value berupa byte/binary, encode ke base64
                if hasattr(value, 'values'):
                    # untuk MakerNote atau Thumbnail binary
                    try:
                        val_bytes = bytes(value.values)
                        metadata[tag] = encode_binary(val_bytes)
                    except Exception:
                        metadata[tag] = str(value)
                else:
                    metadata[tag] = str(value)
    except Exception:
        pass

    return metadata

def process_images(folder, out_json, progress_var, status_var, progress_bar, root):
    rows = []
    files = []

    for dirpath, _, filenames in os.walk(folder):
        for fn in filenames:
            if Path(fn).suffix.lower() in IMAGE_EXTS:
                files.append(os.path.join(dirpath, fn))

    total = len(files)
    if total == 0:
        messagebox.showwarning("Tidak ada file", "Tidak ditemukan gambar dalam folder.")
        root.destroy()
        return

    for i, f in enumerate(files):
        try:
            metadata = get_exif_data(f)
            row = {
                "no": i + 1,
                "source_file": str(Path(f).resolve()),
                "metadata": metadata
            }
            rows.append(row)
        except Exception as e:
            rows.append({
                "no": i + 1,
                "source_file": str(Path(f).resolve()),
                "error": str(e)
            })

        # update progress
        progress_var.set((i+1) / total * 100)
        status_var.set(f"Memproses {i+1}/{total} file...")
        progress_bar.update()

    # simpan ke JSON
    try:
        with open(out_json, "w", encoding="utf-8") as f:
            json.dump(rows, f, indent=2, ensure_ascii=False)
        messagebox.showinfo("Selesai", f"Selesai mengekspor {total} file.\nOutput: {out_json}")
    except Exception as e:
        messagebox.showerror("Error saat menyimpan JSON", str(e))
    finally:
        root.destroy()

def main():
    try:
        folder = choose_folder()
        if not folder:
            return
        out_json = choose_output("hasildata.json")
        if not out_json:
            return

        # Buat window progress
        root = Tk()
        root.title("Proses Ekstraksi EXIF")
        root.geometry("400x120")
        root.resizable(False, False)

        status_var = StringVar()
        status_var.set("Menyiapkan...")

        progress_var = DoubleVar()
        progress_bar = ttk.Progressbar(root, orient="horizontal", length=350, mode="determinate", variable=progress_var, maximum=100)
        progress_bar.pack(pady=20)

        lbl_status = Label(root, textvariable=status_var)
        lbl_status.pack()

        root.after(100, lambda: process_images(folder, out_json, progress_var, status_var, progress_bar, root))
        root.mainloop()

    except Exception as e:
        traceback.print_exc()
        messagebox.showerror("Error", str(e))

if __name__ == "__main__":
    main()
