"""
Pengunduh Laporan Keuangan Publikasi BPRS dari cfs.ojk.go.id.

Sumber data: Microsoft ReportViewer (SSRS) yang di-embed OJK di
https://cfs.ojk.go.id/cfs/ReportViewerForm.aspx. Setiap laporan diambil dengan:
  1. GET ReportViewerForm.aspx dengan parameter bank/periode/jenis laporan
     -> server merender report dan menyisipkan ControlID pada ExportUrlBase.
  2. GET Reserved.ReportViewerWebControl.axd dengan ControlID tsb + Format=EXCELOPENXML
     -> mengembalikan file .xlsx asli dari laporan tersebut.

Catatan hasil investigasi:
- BPRS hanya melaporkan TRIWULANAN (Maret/Juni/September/Desember) - tidak ada
  laporan bulanan untuk bulan lain, di semua tahun yang diuji.
- OJK mengganti skema kode laporan mulai periode Desember 2019 (POJK 37/2019):
    * Periode < Desember 2019 memakai kategori "BPS-900-xxxxxx" (format lama),
      di mana Kualitas Aset Produktif, Rasio Keuangan, dan Informasi Lainnya
      masih digabung dalam SATU laporan ("KAP dan Informasi Lain"). Fungsi ini
      memisahkannya menjadi 3 sheet berdasarkan pola baris (baris persentase
      -> Rasio, baris berawalan '*' -> Info Lainnya, sisanya -> Kualitas Aset).
    * Periode >= Desember 2019 memakai kategori "BPS-901-xxxxxx" (format baru),
      di mana kesembilan laporan sudah tersedia terpisah.
- Parameter BankCode (nama bank) divalidasi oleh server dan harus sama persis
  dengan nama resmi yang tercatat di OJK untuk kode bank tersebut.
"""

import os
import re
import time
from copy import copy
from io import BytesIO
from urllib.parse import quote

import requests
from openpyxl import Workbook, load_workbook

BASE_URL = "https://cfs.ojk.go.id/cfs"
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 "
        "(KHTML, like Gecko) Version/17.0 Safari/605.1.15"
    ),
    "Referer": f"{BASE_URL}/",
}

BULAN_TRIWULAN_VALID = (3, 6, 9, 12)
PERIODE_TRANSISI_FORMAT = (2019, 12)  # mulai periode ini OJK memakai kategori baru (901)

# Urutan sheet pada file output, sesuai urutan laporan yang diminta
URUTAN_SHEET = [
    "Posisi_Keuangan",
    "Laba_Rugi",
    "Kontinjensi",
    "Rasio",
    "Zakat_Wakaf",
    "Dana_Kebajikan",
    "Bagi_Hasil",
    "Kualitas_Aset",
    "Info_Lainnya",
]

JUDUL_LAPORAN = {
    "Posisi_Keuangan": "Laporan Posisi Keuangan",
    "Laba_Rugi": "Laporan Laba Rugi Publikasi",
    "Kontinjensi": "Komitmen Kontinjensi",
    "Rasio": "Rasio Keuangan",
    "Zakat_Wakaf": "Laporan Sumber dan Penyaluran Zakat dan Wakaf",
    "Dana_Kebajikan": "Laporan Sumber dan Penggunaan Dana Kebajikan",
    "Bagi_Hasil": "Laporan Distribusi Bagi Hasil",
    "Kualitas_Aset": "Laporan Kualitas Aset Produktif",
    "Info_Lainnya": "Laporan Informasi Lainnya",
}

# Pemetaan sheet -> kode FinancialReportTypeCode (BPS-<kategori>-<kode>) per format
PEMETAAN_KODE_LAMA = {  # kategori 900, periode < Desember 2019
    "Posisi_Keuangan": "000001",
    "Laba_Rugi": "000002",
    "Kontinjensi": "000003",
    "Kualitas_Aset": "000004",  # digabung (lihat SHEET_GABUNGAN_LAMA)
    "Rasio": "000004",
    "Info_Lainnya": "000004",
    "Zakat_Wakaf": "000005",
    "Dana_Kebajikan": "000006",
    "Bagi_Hasil": "000007",
}
SHEET_GABUNGAN_LAMA = {"Kualitas_Aset", "Rasio", "Info_Lainnya"}

PEMETAAN_KODE_BARU = {  # kategori 901, periode >= Desember 2019
    "Posisi_Keuangan": "000001",
    "Laba_Rugi": "000002",
    "Rasio": "000003",
    "Zakat_Wakaf": "000004",
    "Dana_Kebajikan": "000005",
    "Bagi_Hasil": "000006",
    "Kualitas_Aset": "000007",
    "Info_Lainnya": "000008",
    "Kontinjensi": "000009",
}

CONTROL_ID_RE = re.compile(r"ControlID=([a-f0-9]{32})")


def kategori_untuk_periode(tahun: int, bulan: int) -> str:
    """Tentukan kategori FinancialReportTypeCode berdasarkan periode (lihat docstring modul)."""
    return "901" if (tahun, bulan) >= PERIODE_TRANSISI_FORMAT else "900"


def daftar_periode(tahun_mulai: int, tahun_akhir: int, daftar_bulan=BULAN_TRIWULAN_VALID):
    """Hasilkan urutan (tahun, bulan) kronologis untuk rentang yang diminta."""
    bulan_terurut = sorted(daftar_bulan)
    for tahun in range(tahun_mulai, tahun_akhir + 1):
        for bulan in bulan_terurut:
            yield tahun, bulan


def ambil_laporan(session: requests.Session, kode_bprs: str, nama_bprs: str,
                   tahun: int, bulan: int, kategori: str, kode: str):
    """Ambil workbook laporan dari OJK, atau None jika tidak tersedia untuk periode ini."""
    url_viewer = (
        f"{BASE_URL}/ReportViewerForm.aspx"
        f"?BankCodeNumber={kode_bprs}"
        f"&BankCode={quote(nama_bprs)}"
        f"&Month={bulan:02d}&Year={tahun}"
        f"&FinancialReportPeriodTypeCode=R"
        f"&FinancialReportTypeCode=BPS-{kategori}-{kode}"
    )

    percobaan_maks = 3
    for percobaan in range(percobaan_maks):
        try:
            resp = session.get(url_viewer, headers=HEADERS, timeout=60)
            resp.raise_for_status()
            match = CONTROL_ID_RE.search(resp.text)
            if not match:
                # Bisa berarti periode memang tidak tersedia, atau respons
                # transien (WAF/timeout momentar) - coba ulang beberapa kali
                # sebelum menyimpulkan datanya benar-benar tidak ada.
                if percobaan < percobaan_maks - 1:
                    time.sleep(2)
                    continue
                return None

            control_id = match.group(1)
            url_export = (
                f"{BASE_URL}/Reserved.ReportViewerWebControl.axd"
                f"?Culture=1033&CultureOverrides=True&UICulture=1033&UICultureOverrides=True"
                f"&ReportStack=1&ControlID={control_id}&Mode=true&OpType=Export"
                f"&FileName=Report&ContentDisposition=OnlyHtmlInline&Format=EXCELOPENXML"
            )
            resp_export = session.get(url_export, headers=HEADERS, timeout=60)
            resp_export.raise_for_status()
            return load_workbook(BytesIO(resp_export.content))
        except (requests.RequestException, OSError):
            if percobaan < percobaan_maks - 1:
                time.sleep(2)
                continue
            return None
    return None


def salin_sheet_dengan_format(ws_sumber, wb_tujuan, nama_sheet: str):
    """Salin isi + format (style, merge, lebar kolom) satu sheet ke workbook tujuan."""
    ws_baru = wb_tujuan.create_sheet(title=nama_sheet)

    for row in ws_sumber.iter_rows():
        for cell in row:
            sel_baru = ws_baru.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                sel_baru.font = copy(cell.font)
                sel_baru.fill = copy(cell.fill)
                sel_baru.border = copy(cell.border)
                sel_baru.alignment = copy(cell.alignment)
                sel_baru.number_format = cell.number_format

    for rentang in ws_sumber.merged_cells.ranges:
        ws_baru.merge_cells(str(rentang))

    for kolom, dim in ws_sumber.column_dimensions.items():
        if dim.width:
            ws_baru.column_dimensions[kolom].width = dim.width

    for baris, dim in ws_sumber.row_dimensions.items():
        if dim.height:
            ws_baru.row_dimensions[baris].height = dim.height


def pisahkan_laporan_gabungan_lama(ws_sumber):
    """
    Pisahkan laporan lama "KAP dan Informasi Lain" (format 900) menjadi 3
    kelompok baris: Kualitas_Aset, Rasio, Info_Lainnya.
    Baris diklasifikasi berdasarkan isi kolom pertama:
      - diawali '*'      -> Info_Lainnya (catatan kaki)
      - mengandung '(%)' -> Rasio (baris rasio keuangan)
      - lainnya          -> Kualitas_Aset
    Baris pembuka (judul laporan, nama bank, dsb) sebelum baris header tabel
    ("Pos-pos") disalin ke ketiga sheet agar tetap informatif saat dibuka sendiri.
    """
    semua_baris = list(ws_sumber.iter_rows(values_only=True))

    preamble, baris_header, baris_data = [], None, []
    mode_data = False
    for baris in semua_baris:
        if not mode_data:
            if any(v == "Pos-pos" for v in baris if v is not None):
                baris_header = baris
                mode_data = True
            else:
                preamble.append(baris)
        else:
            baris_data.append(baris)

    hasil = {"Kualitas_Aset": [], "Rasio": [], "Info_Lainnya": []}
    for baris in baris_data:
        label = str(baris[0]).strip() if baris[0] is not None else ""
        if not label:
            continue
        if label.startswith("*"):
            hasil["Info_Lainnya"].append(baris)
        elif "(%)" in label:
            hasil["Rasio"].append(baris)
        else:
            hasil["Kualitas_Aset"].append(baris)

    # Header sintetis "Nilai Rasio (%)" disisipkan agar sheet Rasio hasil pisahan format
    # lama tetap bisa dikenali oleh preprocessor.py dengan pola header yang sama
    # seperti format baru (lihat cari_kolom_nilai di preprocessor.py). Kolom nilai
    # dideteksi dari posisi angka pada baris data asli, bukan ditebak dari lebar baris,
    # karena lebar baris tidak selalu sama dengan posisi kolom nilai sebenarnya.
    lebar = len(preamble[-1]) if preamble else 2
    kolom_nilai_rasio = lebar - 1
    for baris in hasil["Rasio"]:
        for idx, v in enumerate(baris):
            if isinstance(v, (int, float)):
                kolom_nilai_rasio = idx
                break
        else:
            continue
        break
    header_rasio = tuple(["Pos-pos"] + [None] * (kolom_nilai_rasio - 1) + ["Nilai Rasio (%)"] +
                          [None] * (lebar - kolom_nilai_rasio - 1))

    hasil["Kualitas_Aset"] = preamble + ([baris_header] if baris_header else []) + hasil["Kualitas_Aset"]
    hasil["Rasio"] = preamble + [header_rasio] + hasil["Rasio"]
    hasil["Info_Lainnya"] = preamble + hasil["Info_Lainnya"]
    return hasil


def tulis_sheet_dari_baris(wb_tujuan, nama_sheet: str, daftar_baris):
    ws_baru = wb_tujuan.create_sheet(title=nama_sheet)
    for baris in daftar_baris:
        ws_baru.append(baris)


def tulis_sheet_kosong(wb_tujuan, nama_sheet: str, tahun: int, bulan: int):
    ws_baru = wb_tujuan.create_sheet(title=nama_sheet)
    ws_baru.append([JUDUL_LAPORAN[nama_sheet]])
    ws_baru.append([f"Periode {bulan:02d}-{tahun}"])
    ws_baru.append([])
    ws_baru.append(["Data tidak tersedia untuk periode ini"])


def unduh_satu_periode(session, kode_bprs, nama_bprs, tahun, bulan, out_dir="downloads"):
    """
    Unduh seluruh 9 laporan untuk satu periode (tahun, bulan) dan simpan 1 file xlsx
    ke dalam folder out_dir/<tahun>/ (dibuat otomatis jika belum ada).
    """
    kategori = kategori_untuk_periode(tahun, bulan)
    pemetaan = PEMETAAN_KODE_LAMA if kategori == "900" else PEMETAAN_KODE_BARU

    wb_tujuan = Workbook()
    wb_tujuan.remove(wb_tujuan.worksheets[0])

    cache_laporan = {}
    hasil_pisah_lama = None
    ada_data = False

    for nama_sheet in URUTAN_SHEET:
        kode = pemetaan.get(nama_sheet)
        if kode is None:
            tulis_sheet_kosong(wb_tujuan, nama_sheet, tahun, bulan)
            continue

        if kode not in cache_laporan:
            cache_laporan[kode] = ambil_laporan(
                session, kode_bprs, nama_bprs, tahun, bulan, kategori, kode
            )
            time.sleep(0.4)

        wb_sumber = cache_laporan[kode]

        if kategori == "900" and nama_sheet in SHEET_GABUNGAN_LAMA:
            if wb_sumber is None:
                tulis_sheet_kosong(wb_tujuan, nama_sheet, tahun, bulan)
                continue
            if hasil_pisah_lama is None:
                hasil_pisah_lama = pisahkan_laporan_gabungan_lama(wb_sumber.active)
            tulis_sheet_dari_baris(wb_tujuan, nama_sheet, hasil_pisah_lama[nama_sheet])
            ada_data = True
            continue

        if wb_sumber is None:
            tulis_sheet_kosong(wb_tujuan, nama_sheet, tahun, bulan)
        else:
            salin_sheet_dengan_format(wb_sumber.active, wb_tujuan, nama_sheet)
            ada_data = True

    folder_tahun = os.path.join(out_dir, str(tahun))
    os.makedirs(folder_tahun, exist_ok=True)
    nama_file = f"{kode_bprs}_{tahun}_{bulan:02d}.xlsx"
    path_file = os.path.join(folder_tahun, nama_file)
    wb_tujuan.save(path_file)
    return path_file, ada_data


def unduh_laporan(kode_bprs: str, nama_bprs: str, tahun_mulai: int, tahun_akhir: int,
                   daftar_bulan=BULAN_TRIWULAN_VALID, out_dir: str = "downloads",
                   on_log=print, on_progress=None):
    """
    Unduh laporan keuangan publikasi BPRS untuk rentang tahun & bulan yang diberikan.
    Hasil disimpan ke out_dir/<tahun>/<kode>_<tahun>_<bulan>.xlsx, satu subfolder per tahun.

    Catatan: BPRS hanya melaporkan triwulanan (bulan 3, 6, 9, 12). Bulan lain
    akan selalu menghasilkan sheet "Data tidak tersedia".

    on_log(pesan: str) dipanggil untuk setiap baris progres (default: print).
    on_progress(selesai: int, total: int) dipanggil setelah setiap periode
    selesai diproses, untuk keperluan progress bar di GUI (opsional).

    Mengembalikan list path file .xlsx yang berhasil dibuat.
    """
    session = requests.Session()
    hasil_file = []
    daftar = list(daftar_periode(tahun_mulai, tahun_akhir, daftar_bulan))
    total = len(daftar)

    for idx, (tahun, bulan) in enumerate(daftar, start=1):
        on_log(f"Memproses periode {bulan:02d}-{tahun}...")
        path_file, ada_data = unduh_satu_periode(session, kode_bprs, nama_bprs, tahun, bulan, out_dir)
        hasil_file.append(path_file)
        status = "berhasil" if ada_data else "tidak ada data tersedia"
        on_log(f"  -> {path_file} ({status})")
        if on_progress is not None:
            on_progress(idx, total)

    return hasil_file


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Unduh laporan keuangan publikasi BPRS dari OJK")
    parser.add_argument("--kode", default="620002", help="Kode BPRS")
    parser.add_argument("--nama", default="PT Bank Perekonomian Rakyat Syariah Amanah Rabbaniah",
                         help="Nama resmi BPRS sesuai data OJK (wajib sama persis)")
    parser.add_argument("--tahun-mulai", type=int, default=2017)
    parser.add_argument("--tahun-akhir", type=int, default=2025)
    parser.add_argument("--bulan", type=int, nargs="+", default=list(BULAN_TRIWULAN_VALID),
                         help="Daftar bulan triwulanan yang diunduh (pilihan: 3 6 9 12)")
    parser.add_argument("--out-dir", default="downloads", help="Folder output (subfolder per tahun dibuat otomatis)")
    args = parser.parse_args()

    unduh_laporan(args.kode, args.nama, args.tahun_mulai, args.tahun_akhir, args.bulan, args.out_dir)
