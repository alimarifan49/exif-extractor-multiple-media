import os
import shutil
import tkinter as tk
from tkinter import filedialog, ttk, messagebox
from pathlib import Path
import threading
import queue

# daftar ekstensi umum gambar & video
GAMBAR_EXT = [".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tiff", ".webp"]
VIDEO_EXT = [".mp4", ".avi", ".mov", ".mkv", ".3gp", ".wmv"]

progress_queue = queue.Queue()

def pilih_folder():
    folder = filedialog.askdirectory()
    if folder:
        selected_folder.set(folder)

def proses_ekstrak():
    folder = selected_folder.get()
    if not folder:
        messagebox.showerror("Error", "Pilih folder terlebih dahulu!")
        return

    out_dir = Path(folder) / "EKSTRAK"
    out_dir.mkdir(exist_ok=True)

    file_list = []
    for root, dirs, files in os.walk(folder):
        for file in files:
            filepath = Path(root) / file
            ext = filepath.suffix.lower()
            if ext in GAMBAR_EXT or ext in VIDEO_EXT:
                file_list.append(filepath)
            elif ext == "":  # file tanpa ekstensi
                if filepath.stat().st_size > 0 and filepath.stat().st_size < 10*1024*1024:
                    file_list.append(filepath)

    total = len(file_list)
    if total == 0:
        messagebox.showinfo("Info", "Tidak ada file ditemukan.")
        return

    # reset progress
    progress_bar["maximum"] = total
    progress_bar["value"] = 0
    status_label.config(text="Memulai ekstraksi...")

    # jalankan di thread lain
    def worker():
        for i, file in enumerate(file_list, 1):
            try:
                shutil.copy2(file, out_dir)
            except Exception as e:
                print(f"Gagal copy {file}: {e}")
            progress_queue.put((i, total))  # kirim status ke queue
        progress_queue.put("DONE")

    threading.Thread(target=worker, daemon=True).start()
    root.after(100, update_progress)

def update_progress():
    try:
        while True:
            msg = progress_queue.get_nowait()
            if msg == "DONE":
                status_label.config(text="Selesai ✔")
                messagebox.showinfo("Selesai", "Ekstraksi selesai!")
                return
            else:
                i, total = msg
                progress_bar["value"] = i
                status_label.config(text=f"Menyalin file {i} dari {total}...")
    except queue.Empty:
        pass
    root.after(100, update_progress)

# GUI
root = tk.Tk()
root.title("Ekstraktor Gambar/Video")

selected_folder = tk.StringVar()

frame = tk.Frame(root, padx=10, pady=10)
frame.pack()

btn_folder = tk.Button(frame, text="Pilih Folder", command=pilih_folder)
btn_folder.grid(row=0, column=0, pady=5)

entry_folder = tk.Entry(frame, textvariable=selected_folder, width=50)
entry_folder.grid(row=0, column=1, padx=5)

btn_proses = tk.Button(frame, text="Process", command=proses_ekstrak)
btn_proses.grid(row=1, column=0, columnspan=2, pady=10)

progress_bar = ttk.Progressbar(frame, orient="horizontal", length=400, mode="determinate")
progress_bar.grid(row=2, column=0, columnspan=2, pady=5)

status_label = tk.Label(frame, text="", anchor="w")
status_label.grid(row=3, column=0, columnspan=2, sticky="w")

root.mainloop()
