"""
Aplikasi desktop (GUI) untuk mengunduh & mengolah Laporan Keuangan Publikasi
BPRS dari OJK. Dibangun dengan tkinter (bawaan Python) supaya bisa dibungkus
jadi satu file executable (.exe/.app) dengan PyInstaller - lihat build_app.sh.

Jalankan langsung dengan: python3 gui.py
"""

import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

from downloader import BULAN_TRIWULAN_VALID, daftar_periode, unduh_laporan
from preprocessor import buat_rekap_tren, temukan_file_periode

NAMA_BULAN = {3: "Maret", 6: "Juni", 9: "September", 12: "Desember"}


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Pengunduh Laporan Keuangan BPRS - OJK")
        self.geometry("760x600")
        self.minsize(700, 520)

        self.antrian = queue.Queue()
        self.sedang_berjalan = False

        self._bangun_form()
        self._bangun_tombol()
        self._bangun_progress()
        self._bangun_log()

        self.after(100, self._proses_antrian)

    # ---------- UI ----------

    def _bangun_form(self):
        frame = ttk.LabelFrame(self, text="Parameter")
        frame.pack(fill="x", padx=10, pady=10)

        self.var_kode = tk.StringVar(value="620002")
        self.var_nama = tk.StringVar(value="PT Bank Perekonomian Rakyat Syariah Amanah Rabbaniah")
        self.var_tahun_mulai = tk.StringVar(value="2017")
        self.var_tahun_akhir = tk.StringVar(value="2025")
        self.var_out_dir = tk.StringVar(value="downloads")
        self.var_bulan = {b: tk.BooleanVar(value=True) for b in BULAN_TRIWULAN_VALID}

        baris = 0
        ttk.Label(frame, text="Kode BPRS").grid(row=baris, column=0, sticky="w", padx=5, pady=4)
        ttk.Entry(frame, textvariable=self.var_kode, width=15).grid(row=baris, column=1, sticky="w", padx=5)

        ttk.Label(frame, text="Tahun Mulai").grid(row=baris, column=2, sticky="w", padx=5)
        ttk.Entry(frame, textvariable=self.var_tahun_mulai, width=8).grid(row=baris, column=3, sticky="w", padx=5)

        ttk.Label(frame, text="Tahun Akhir").grid(row=baris, column=4, sticky="w", padx=5)
        ttk.Entry(frame, textvariable=self.var_tahun_akhir, width=8).grid(row=baris, column=5, sticky="w", padx=5)

        baris += 1
        ttk.Label(frame, text="Nama BPRS (harus sama persis dengan data OJK)").grid(
            row=baris, column=0, columnspan=2, sticky="w", padx=5, pady=4)
        ttk.Entry(frame, textvariable=self.var_nama, width=60).grid(
            row=baris, column=2, columnspan=4, sticky="we", padx=5)

        baris += 1
        ttk.Label(frame, text="Bulan triwulanan").grid(row=baris, column=0, sticky="w", padx=5, pady=4)
        kolom = 1
        for b in BULAN_TRIWULAN_VALID:
            ttk.Checkbutton(frame, text=NAMA_BULAN[b], variable=self.var_bulan[b]).grid(
                row=baris, column=kolom, sticky="w")
            kolom += 1

        baris += 1
        ttk.Label(frame, text="Folder Output").grid(row=baris, column=0, sticky="w", padx=5, pady=4)
        ttk.Entry(frame, textvariable=self.var_out_dir, width=40).grid(
            row=baris, column=1, columnspan=3, sticky="we", padx=5)
        ttk.Button(frame, text="Browse...", command=self._pilih_folder).grid(
            row=baris, column=4, sticky="w", padx=5)
        ttk.Button(frame, text="Buka Folder", command=self._buka_folder).grid(
            row=baris, column=5, sticky="w", padx=5)

        for c in range(6):
            frame.columnconfigure(c, weight=1)

    def _bangun_tombol(self):
        frame = ttk.Frame(self)
        frame.pack(fill="x", padx=10, pady=(0, 5))

        self.btn_download = ttk.Button(frame, text="1. Download Laporan", command=self._mulai_download)
        self.btn_download.pack(side="left", padx=5)

        self.btn_preprocess = ttk.Button(frame, text="2. Buat Rekap Tren", command=self._mulai_preprocess)
        self.btn_preprocess.pack(side="left", padx=5)

    def _bangun_progress(self):
        self.progress = ttk.Progressbar(self, mode="determinate")
        self.progress.pack(fill="x", padx=10, pady=(0, 5))
        self.label_status = ttk.Label(self, text="Siap.")
        self.label_status.pack(fill="x", padx=10)

    def _bangun_log(self):
        frame = ttk.LabelFrame(self, text="Log")
        frame.pack(fill="both", expand=True, padx=10, pady=10)
        self.area_log = scrolledtext.ScrolledText(frame, state="disabled", wrap="word")
        self.area_log.pack(fill="both", expand=True)

    # ---------- Aksi tombol ----------

    def _pilih_folder(self):
        folder = filedialog.askdirectory(initialdir=self.var_out_dir.get() or ".")
        if folder:
            self.var_out_dir.set(folder)

    def _buka_folder(self):
        folder = self.var_out_dir.get().strip() or "."
        os.makedirs(folder, exist_ok=True)
        if sys.platform == "darwin":
            subprocess.run(["open", folder])
        elif sys.platform.startswith("win"):
            os.startfile(folder)  # noqa: type-checker tidak tahu ini Windows-only, aman di runtime
        else:
            subprocess.run(["xdg-open", folder])

    def _ambil_parameter(self):
        kode = self.var_kode.get().strip()
        nama = self.var_nama.get().strip()
        out_dir = self.var_out_dir.get().strip() or "downloads"
        bulan_dipilih = [b for b, v in self.var_bulan.items() if v.get()]

        if not kode:
            raise ValueError("Kode BPRS tidak boleh kosong.")
        if not nama:
            raise ValueError("Nama BPRS tidak boleh kosong.")
        try:
            tahun_mulai = int(self.var_tahun_mulai.get())
            tahun_akhir = int(self.var_tahun_akhir.get())
        except ValueError:
            raise ValueError("Tahun Mulai / Tahun Akhir harus berupa angka.")
        if tahun_mulai > tahun_akhir:
            raise ValueError("Tahun Mulai tidak boleh lebih besar dari Tahun Akhir.")
        if not bulan_dipilih:
            raise ValueError("Pilih minimal satu bulan triwulanan.")

        return kode, nama, tahun_mulai, tahun_akhir, bulan_dipilih, out_dir

    def _mulai_download(self):
        if self.sedang_berjalan:
            return
        try:
            kode, nama, tahun_mulai, tahun_akhir, bulan_dipilih, out_dir = self._ambil_parameter()
        except ValueError as e:
            messagebox.showwarning("Input tidak valid", str(e))
            return

        total = len(list(daftar_periode(tahun_mulai, tahun_akhir, bulan_dipilih)))
        self._jalankan_di_background(
            target=unduh_laporan,
            kwargs=dict(
                kode_bprs=kode, nama_bprs=nama, tahun_mulai=tahun_mulai, tahun_akhir=tahun_akhir,
                daftar_bulan=bulan_dipilih, out_dir=out_dir,
                on_log=self._kirim_log, on_progress=self._kirim_progress,
            ),
            total=total,
            label_mulai=f"Mengunduh {total} periode...",
        )

    def _mulai_preprocess(self):
        if self.sedang_berjalan:
            return
        try:
            kode, _nama, tahun_mulai, tahun_akhir, bulan_dipilih, out_dir = self._ambil_parameter()
        except ValueError as e:
            messagebox.showwarning("Input tidak valid", str(e))
            return

        file_ditemukan = temukan_file_periode(kode, tahun_mulai, tahun_akhir, bulan_dipilih, out_dir)
        if not file_ditemukan:
            messagebox.showwarning(
                "Belum ada data",
                f"Tidak ada file hasil download ditemukan di '{out_dir}' untuk rentang/bulan ini.\n"
                "Jalankan \"1. Download Laporan\" dahulu.",
            )
            return

        self._jalankan_di_background(
            target=buat_rekap_tren,
            kwargs=dict(
                kode_bprs=kode, tahun_mulai=tahun_mulai, tahun_akhir=tahun_akhir,
                daftar_bulan=bulan_dipilih, in_dir=out_dir,
                on_log=self._kirim_log, on_progress=self._kirim_progress,
            ),
            total=len(file_ditemukan),
            label_mulai=f"Membuat rekap tren dari {len(file_ditemukan)} file...",
        )

    # ---------- Threading & komunikasi ----------

    def _jalankan_di_background(self, target, kwargs, total, label_mulai):
        self.sedang_berjalan = True
        self.btn_download.state(["disabled"])
        self.btn_preprocess.state(["disabled"])
        self.progress["value"] = 0
        self.progress["maximum"] = max(total, 1)
        self.label_status.config(text=label_mulai)
        self._tulis_log(label_mulai)

        def kerja():
            try:
                target(**kwargs)
                self.antrian.put(("selesai", True, None))
            except Exception as e:  # noqa: tampilkan apa pun errornya ke user, jangan sampai thread diam-diam mati
                self.antrian.put(("selesai", False, str(e)))

        threading.Thread(target=kerja, daemon=True).start()

    def _kirim_log(self, pesan: str):
        self.antrian.put(("log", pesan))

    def _kirim_progress(self, selesai: int, total: int):
        self.antrian.put(("progress", selesai, total))

    def _proses_antrian(self):
        try:
            while True:
                item = self.antrian.get_nowait()
                tipe = item[0]
                if tipe == "log":
                    self._tulis_log(item[1])
                elif tipe == "progress":
                    _, selesai, total = item
                    self.progress["maximum"] = max(total, 1)
                    self.progress["value"] = selesai
                    self.label_status.config(text=f"Memproses {selesai}/{total}...")
                elif tipe == "selesai":
                    _, ok, error = item
                    self._selesai(ok, error)
        except queue.Empty:
            pass
        self.after(100, self._proses_antrian)

    def _selesai(self, ok: bool, error):
        self.sedang_berjalan = False
        self.btn_download.state(["!disabled"])
        self.btn_preprocess.state(["!disabled"])
        if ok:
            self.label_status.config(text="Selesai.")
            self._tulis_log("=== SELESAI ===")
        else:
            self.label_status.config(text="Terjadi error.")
            self._tulis_log(f"=== ERROR: {error} ===")
            messagebox.showerror("Terjadi error", error)

    def _tulis_log(self, pesan: str):
        self.area_log.config(state="normal")
        self.area_log.insert("end", pesan + "\n")
        self.area_log.see("end")
        self.area_log.config(state="disabled")


if __name__ == "__main__":
    App().mainloop()
