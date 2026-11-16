"""
Membuat rekap tren dari file-file laporan BPRS yang sudah diunduh oleh downloader.py.

Satu file rekap Excel dihasilkan, dengan baris = pos/akun dan kolom = periode
(format "TTTT-BB"), satu sheet per jenis laporan (kecuali Info_Lainnya yang
isinya kualitatif/non-angka sehingga tidak relevan untuk tren), KECUALI
Kualitas_Aset yang punya breakdown kualitas per akun (L/DPK/KL/D/M/Jumlah)
sehingga dipecah jadi 6 sheet terpisah: Kualitas_Aset_L, Kualitas_Aset_DPK,
Kualitas_Aset_KL, Kualitas_Aset_D, Kualitas_Aset_M, Kualitas_Aset_Jumlah
(lihat ekstrak_seri_kualitas_aset).

Pendeteksian kolom nilai untuk sheet selain Kualitas_Aset dilakukan berbasis
TEKS header yang dikenali (bukan posisi kolom), karena struktur kolom laporan
OJK berbeda antara format lama (periode < Desember 2019) dan format baru,
serta memakai indentasi kolom (merged cells) yang bisa bergeser antar jenis
laporan:

  - "Jumlah Bagi Hasil" /
    "...Jumlah Bonus dan Bagi Hasil" -> kolom nilai pada Bagi_Hasil
  - "Nilai Rasio (%)"             -> kolom nilai pada Rasio (format baru,
                                      serta header sintetis yang disisipkan
                                      downloader.py untuk Rasio hasil pemisahan
                                      format lama)
  - "Posisi Tanggal Laporan" /
    "Posisi <Bulan> <tahun>"      -> kolom nilai periode berjalan pada laporan
                                      2 kolom (posisi saat ini vs tahun lalu)
"""

import glob
import re
from datetime import date

from openpyxl import Workbook, load_workbook

FORMAT_TANGGAL_PERIODE = "yyyy-mm"
# 3 desimal untuk nilai bukan nol; nilai nol ditampilkan "0" polos (tanpa
# ",000") lewat bagian ketiga format Excel (positif;negatif;nol;teks).
FORMAT_ANGKA_NILAI = "#,##0.000;-#,##0.000;0"

# Sheet sumber (nama sheet di file hasil download per periode) yang diolah
# dengan ekstraksi "satu kolom nilai" biasa (lihat ekstrak_seri).
# Info_Lainnya sengaja dilewati: isinya daftar pengurus/pemegang saham,
# bukan nilai yang bisa ditren-kan antar periode.
SHEET_SUMBER_TUNGGAL = [
    "Posisi_Keuangan",
    "Laba_Rugi",
    "Kontinjensi",
    "Rasio",
    "Zakat_Wakaf",
    "Dana_Kebajikan",
    "Bagi_Hasil",
]

# Kualitas_Aset punya breakdown kualitas (L/DPK/KL/D/M/Jumlah) per akun -
# dipecah jadi 6 sheet rekap terpisah, satu per kolom kualitas, sesuai data
# aslinya (lihat ekstrak_seri_kualitas_aset). DPK tidak ada pada format lama
# (periode < Desember 2019) sehingga Kualitas_Aset_DPK akan kosong untuk
# periode tersebut - ini mencerminkan data asli, bukan bug.
KUALITAS_ASET_SUB = ["L", "DPK", "KL", "D", "M", "Jumlah"]
SHEET_KUALITAS_ASET = [f"Kualitas_Aset_{sub}" for sub in KUALITAS_ASET_SUB]

# Urutan sheet pada file rekap output
SHEET_TREN = SHEET_SUMBER_TUNGGAL + SHEET_KUALITAS_ASET

POLA_KOLOM_NILAI = [
    lambda s: "jumlah bagi hasil" in s.lower(),
    lambda s: "bonus dan bagi hasil" in s.lower(),
    lambda s: s.strip().lower() == "nilai rasio (%)",
    lambda s: "posisi tanggal laporan" in s.lower(),
]

JENDELA_HEADER = 25  # baris pertama yang dipindai untuk mencari header nilai

_POLA_PENOMORAN = re.compile(r"^[\divxlcIVXLC]+[.)]\s*|^[a-zA-Z][.)]\s*")

# Pola hierarki penomoran OJK (bagian atas > Angka > Huruf kecil) - dipakai
# untuk membedakan label generik yang berulang di bawah induk berbeda,
# misal "2. Lainnya" di bawah "I. TAGIHAN KOMITMEN" vs "2. Lainnya" di
# bawah "II. KEWAJIBAN KOMITMEN", "c. Lainnya" di bawah "6. Pembiayaan
# Bagi Hasil" vs "c. Lainnya" di bawah "11. Ekuitas Lain", atau
# "Piutang Murabahah" di bawah "JENIS PENYALURAN DANA - NON PROFIT
# SHARING" vs di bawah "JENIS PENYALURAN DANA - PROFIT SHARING" (lihat
# simpan_seri di buat_rekap_tren).
_POLA_BAGIAN_ANGKA = re.compile(r"^\d+[.)]\s")
_POLA_BAGIAN_HURUF = re.compile(r"^[a-z][.)]\s")
_KATA_SUBTOTAL_GENERIK = {"jumlah", "total"}


def adalah_bagian_atas(label_bersih: str) -> bool:
    """
    Deteksi baris header bagian level teratas: romawi besar (misal
    "I. TAGIHAN KOMITMEN") ATAU judul kapital tanpa nomor (misal
    "JENIS PENGHIMPUNAN DANA - NON PROFIT SHARING") - ditandai dengan
    seluruh hurufnya kapital. Kata subtotal generik seperti "JUMLAH"/
    "TOTAL" dikecualikan supaya tetap dianggap baris biasa di bawah
    bagian yang sedang aktif (bukan header baru), karena kata itu sendiri
    berulang di tiap kelompok dan butuh konteks induknya untuk dibedakan.
    """
    huruf_saja = re.sub(r"[^A-Za-z]", "", label_bersih)
    if not huruf_saja or not huruf_saja.isupper():
        return False
    return normalisasi_label(label_bersih) not in _KATA_SUBTOTAL_GENERIK


def normalisasi_label(label: str) -> str:
    """
    Kunci join antar periode: buang penomoran di awal label ("12.", "a.",
    "I.", dst) dan rapikan spasi, supaya variasi penomoran kecil antar
    periode dalam format yang SAMA tetap dianggap satu akun. Perubahan
    istilah/struktur akun akibat pergantian format laporan (lihat
    PERIODE_TRANSISI_FORMAT di downloader.py) tetap akan muncul sebagai
    baris terpisah karena memang berbeda secara substansi, bukan sekadar
    beda penomoran.
    """
    s = _POLA_PENOMORAN.sub("", label.strip())
    return re.sub(r"\s+", " ", s).strip().lower()


def cari_kolom_nilai(rows, tahun: int):
    """Cari (baris_header_idx, kolom_idx) tempat nilai periode berjalan berada."""
    window = rows[:JENDELA_HEADER]
    pola_tahun = lambda s: s.lower().startswith("posisi") and str(tahun) in s
    kandidat = POLA_KOLOM_NILAI + [pola_tahun]

    for pola in kandidat:
        for ridx, row in enumerate(window):
            for cidx, cell in enumerate(row):
                if isinstance(cell, str) and cell.strip() and pola(cell):
                    return ridx, cidx
    return None, None


def cari_skala_satuan(rows) -> float:
    """
    OJK mengganti satuan nilai laporan dari "Ribuan Rp." menjadi "Satuan Rp."
    mulai periode Desember 2024. Kembalikan faktor pengali agar nilai selalu
    dinormalisasi ke skala Ribuan Rupiah (konsisten dengan data periode lama).
    """
    for row in rows[:JENDELA_HEADER]:
        for cell in row:
            if isinstance(cell, str):
                s = cell.strip().lower()
                if s == "satuan rp.":
                    return 0.001
                if s == "ribuan rp.":
                    return 1.0
    return 1.0


def ekstrak_seri(ws, tahun: int, skalakan: bool = True):
    """Ekstrak list (label, nilai) dari satu sheet laporan untuk satu periode."""
    rows = list(ws.iter_rows(values_only=True))
    header_idx, kolom_nilai = cari_kolom_nilai(rows, tahun)
    if kolom_nilai is None:
        return []

    skala = cari_skala_satuan(rows) if skalakan else 1.0

    hasil = []
    for row in rows[header_idx + 1:]:
        label = None
        for cell in row:
            if isinstance(cell, str) and cell.strip():
                label = cell.strip()
                break
        if label is None:
            continue
        nilai = row[kolom_nilai] if kolom_nilai < len(row) else None
        if not isinstance(nilai, (int, float)):
            nilai = None
        elif skala != 1.0:
            nilai = nilai * skala
        hasil.append((label, nilai))
    return hasil


def cari_header_kualitas_aset(rows):
    """
    Cari baris header breakdown kualitas pada sheet Kualitas_Aset (contoh:
    "L | DPK | KL | D | M | Jumlah" pada format baru, atau "L | KL | D | M |
    Jumlah" pada format lama yang tidak punya kolom DPK). Baris header
    dikenali sebagai baris yang mengandung minimal 2 token dari
    KUALITAS_ASET_SUB, supaya tidak salah kena baris data biasa.

    Mengembalikan (baris_header_idx, {token: kolom_idx}) - token yang tidak
    ditemukan pada periode ini (misal DPK pada format lama) tidak akan ada
    di dict hasil.
    """
    window = rows[:JENDELA_HEADER]
    token_set = set(KUALITAS_ASET_SUB)
    for ridx, row in enumerate(window):
        kolom = {}
        for cidx, cell in enumerate(row):
            if isinstance(cell, str) and cell.strip() in token_set:
                kolom[cell.strip()] = cidx
        if len(kolom) >= 2:
            return ridx, kolom
    return None, {}


def ekstrak_seri_kualitas_aset(ws, skalakan: bool = True):
    """
    Ekstrak breakdown kualitas aset per akun, dipecah per kolom (L/DPK/KL/D/
    M/Jumlah). Mengembalikan {token: [(label, nilai), ...]}.
    """
    rows = list(ws.iter_rows(values_only=True))
    header_idx, kolom_per_token = cari_header_kualitas_aset(rows)
    hasil = {token: [] for token in KUALITAS_ASET_SUB}
    if header_idx is None:
        return hasil

    skala = cari_skala_satuan(rows) if skalakan else 1.0

    for row in rows[header_idx + 1:]:
        label = None
        for cell in row:
            if isinstance(cell, str) and cell.strip():
                label = cell.strip()
                break
        if label is None:
            continue
        for token, kolom_idx in kolom_per_token.items():
            nilai = row[kolom_idx] if kolom_idx < len(row) else None
            if not isinstance(nilai, (int, float)):
                nilai = None
            elif skala != 1.0:
                nilai = nilai * skala
            hasil[token].append((label, nilai))
    return hasil


def temukan_file_periode(kode_bprs: str, tahun_mulai: int, tahun_akhir: int,
                          daftar_bulan, in_dir: str = "downloads"):
    """
    Cari file {kode}_{tahun}_{bulan}.xlsx di dalam in_dir/<tahun>/ (struktur folder
    yang dibuat oleh downloader.py) untuk rentang yang diminta.
    """
    hasil = []
    for tahun in range(tahun_mulai, tahun_akhir + 1):
        for bulan in sorted(daftar_bulan):
            pola = f"{in_dir.rstrip('/')}/{tahun}/{kode_bprs}_{tahun}_{bulan:02d}.xlsx"
            cocok = glob.glob(pola)
            if cocok:
                hasil.append((tahun, bulan, cocok[0]))
    return hasil


def buat_rekap_tren(kode_bprs: str, tahun_mulai: int, tahun_akhir: int,
                     daftar_bulan=(3, 6, 9, 12), in_dir: str = "downloads", out_path: str = None,
                     on_log=print, on_progress=None):
    """
    Gabungkan seluruh file periode yang sudah diunduh menjadi satu file rekap
    tren (satu sheet per jenis laporan, baris = akun, kolom = periode).

    on_log(pesan: str) dipanggil untuk setiap baris progres (default: print).
    on_progress(selesai: int, total: int) dipanggil setelah setiap file
    periode selesai diproses, untuk keperluan progress bar di GUI (opsional).

    Mengembalikan path file rekap yang dihasilkan.
    """
    file_periode = temukan_file_periode(kode_bprs, tahun_mulai, tahun_akhir, daftar_bulan, in_dir)
    if not file_periode:
        raise FileNotFoundError(
            f"Tidak ada file {kode_bprs}_<tahun>_<bulan>.xlsx ditemukan di '{in_dir}'. "
            "Jalankan downloader.unduh_laporan() dahulu."
        )

    # data_sheet[nama_sheet] = {kunci_label: {periode_key: nilai}}
    data_sheet = {nama: {} for nama in SHEET_TREN}
    label_tampil = {nama: {} for nama in SHEET_TREN}  # kunci -> label asli (dari periode terbaru)
    # Urutan baris di rekap HARUS ikut urutan baris pada laporan asli, bukan
    # urutan "pertama kali muncul". Kalau cuma pakai first-seen, akun baru
    # yang disisipkan OJK di TENGAH urutan pada periode belakangan (misal
    # "Surat Berharga Syariah" ditambahkan sebagai pos 1 mulai 2025, yang
    # sebelumnya tidak ada) akan nyasar ke paling bawah. Supaya tetap sesuai
    # urutan data asli, dipakai urutan dari PERIODE TERBARU yang punya sheet
    # ini sebagai acuan utama; akun yang hanya ada di periode lama (sudah
    # tidak dipakai lagi) ditaruh di bagian bawah, menurut urutan
    # kemunculannya pertama kali, supaya datanya tidak hilang.
    urutan_historis = {nama: [] for nama in SHEET_TREN}
    urutan_terbaru = {nama: [] for nama in SHEET_TREN}
    daftar_periode_key = []

    total = len(file_periode)
    for idx, (tahun, bulan, path) in enumerate(file_periode, start=1):
        periode_key = f"{tahun}-{bulan:02d}"
        daftar_periode_key.append(periode_key)
        on_log(f"Memproses {path} ...")
        wb = load_workbook(path)

        def simpan_seri(nama_tujuan, seri):
            urutan_kini = []
            jalur: list = [None, None, None]  # [bagian_atas, angka, huruf], reset per sheet per periode
            for label, nilai in seri:
                label_bersih = label.strip()
                sub_kunci = normalisasi_label(label_bersih)
                if not sub_kunci:
                    continue

                if adalah_bagian_atas(label_bersih):
                    jalur[0], jalur[1], jalur[2] = sub_kunci, None, None
                    kunci = sub_kunci
                elif _POLA_BAGIAN_ANGKA.match(label_bersih):
                    jalur[1], jalur[2] = sub_kunci, None
                    kunci = "::".join(j for j in jalur[:2] if j)
                elif _POLA_BAGIAN_HURUF.match(label_bersih):
                    jalur[2] = sub_kunci
                    kunci = "::".join(j for j in jalur if j)
                else:
                    # Baris generik (tanpa penomoran, atau romawi kecil level
                    # lebih dalam seperti "i./ii.") - gabungkan dengan jalur
                    # induk saat ini supaya label berulang (misal "Lainnya")
                    # di bawah induk berbeda tidak saling menimpa data.
                    induk = "::".join(j for j in jalur if j)
                    kunci = f"{induk}::{sub_kunci}" if induk else sub_kunci
                if kunci not in data_sheet[nama_tujuan]:
                    data_sheet[nama_tujuan][kunci] = {}
                    urutan_historis[nama_tujuan].append(kunci)
                label_tampil[nama_tujuan][kunci] = label_bersih
                data_sheet[nama_tujuan][kunci][periode_key] = nilai
                urutan_kini.append(kunci)
            if urutan_kini:
                urutan_terbaru[nama_tujuan] = urutan_kini

        for nama_sheet in SHEET_SUMBER_TUNGGAL:
            if nama_sheet not in wb.sheetnames:
                continue
            seri = ekstrak_seri(wb[nama_sheet], tahun, skalakan=(nama_sheet != "Rasio"))
            simpan_seri(nama_sheet, seri)

        if "Kualitas_Aset" in wb.sheetnames:
            seri_per_token = ekstrak_seri_kualitas_aset(wb["Kualitas_Aset"])
            for token, seri in seri_per_token.items():
                simpan_seri(f"Kualitas_Aset_{token}", seri)

        if on_progress is not None:
            on_progress(idx, total)

    wb_rekap = Workbook()
    wb_rekap.remove(wb_rekap.worksheets[0])

    ws_catatan = wb_rekap.create_sheet(title="Catatan")
    ws_catatan.append(["Catatan rekap tren"])
    ws_catatan.append([])
    ws_catatan.append([
        "OJK mengganti template laporan publikasi BPRS mulai periode Desember 2019 "
        "(POJK 37/2019). Sebagian akun berubah penamaan/breakdown pada titik ini "
        "(contoh: 'Kas' pada format lama terpisah menjadi 'Kas dalam Rupiah' dan "
        "'Kas dalam Valuta Asing' pada format baru)."
    ])
    ws_catatan.append([
        "Baris di setiap sheet rekap disamakan berdasarkan nama akun (setelah "
        "penomoran seperti '1.'/'a.' dibuang). Akun yang berganti nama/struktur "
        "antar format TIDAK digabung otomatis dan akan tampil sebagai baris "
        "terpisah dengan sebagian kolom periode kosong - ini mencerminkan "
        "perubahan template OJK, bukan data yang hilang."
    ])
    ws_catatan.append([
        "OJK juga mengganti satuan nilai laporan dari 'Ribuan Rp.' menjadi "
        "'Satuan Rp.' mulai periode Desember 2024. Nilai pada sheet selain "
        "Rasio sudah otomatis dinormalisasi ke skala Ribuan Rupiah di rekap "
        "ini supaya tren antar periode tetap bisa dibandingkan apa adanya."
    ])
    ws_catatan.append([
        "Laporan Kualitas Aset Produktif punya breakdown kualitas per akun "
        "(Lancar/Dalam Perhatian Khusus/Kurang Lancar/Diragukan/Macet/Jumlah), "
        "sehingga dipecah menjadi 6 sheet terpisah: Kualitas_Aset_L, "
        "Kualitas_Aset_DPK, Kualitas_Aset_KL, Kualitas_Aset_D, Kualitas_Aset_M, "
        "Kualitas_Aset_Jumlah. Kolom DPK tidak ada pada format lama (periode "
        "< Desember 2019), sehingga Kualitas_Aset_DPK kosong untuk periode itu."
    ])
    ws_catatan.column_dimensions["A"].width = 100

    for nama_sheet in SHEET_TREN:
        # Urutan baris = urutan pada periode terbaru, lalu akun yang hanya
        # ada di periode-periode lama (sudah tidak dipakai lagi) ditaruh
        # setelahnya menurut kemunculan pertamanya - lihat catatan di atas.
        sisa_historis = [k for k in urutan_historis[nama_sheet] if k not in urutan_terbaru[nama_sheet]]
        urutan_akhir = urutan_terbaru[nama_sheet] + sisa_historis

        ws = wb_rekap.create_sheet(title=nama_sheet)

        ws.cell(row=1, column=1, value="Pos / Akun")
        for col_idx, periode_key in enumerate(daftar_periode_key, start=2):
            tahun_p, bulan_p = periode_key.split("-")
            sel = ws.cell(row=1, column=col_idx, value=date(int(tahun_p), int(bulan_p), 1))
            sel.number_format = FORMAT_TANGGAL_PERIODE

        for row_idx, kunci in enumerate(urutan_akhir, start=2):
            ws.cell(row=row_idx, column=1, value=label_tampil[nama_sheet][kunci])
            for col_idx, periode_key in enumerate(daftar_periode_key, start=2):
                nilai = data_sheet[nama_sheet][kunci].get(periode_key)
                sel = ws.cell(row=row_idx, column=col_idx, value=nilai)
                if isinstance(nilai, (int, float)):
                    sel.number_format = FORMAT_ANGKA_NILAI

        ws.column_dimensions["A"].width = 55

    if out_path is None:
        out_path = f"{in_dir.rstrip('/')}/{kode_bprs}_rekap_tren.xlsx" if in_dir not in (".", "") \
            else f"{kode_bprs}_rekap_tren.xlsx"
    wb_rekap.save(out_path)
    on_log(f"Berhasil menyimpan rekap tren: {out_path}")
    return out_path


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Buat rekap tren dari laporan BPRS yang sudah diunduh")
    parser.add_argument("--kode", default="620002", help="Kode BPRS")
    parser.add_argument("--tahun-mulai", type=int, default=2017)
    parser.add_argument("--tahun-akhir", type=int, default=2025)
    parser.add_argument("--bulan", type=int, nargs="+", default=[3, 6, 9, 12])
    parser.add_argument("--in-dir", default="downloads",
                         help="Folder tempat file hasil download berada (berisi subfolder per tahun)")
    parser.add_argument("--out", default=None, help="Path file rekap output")
    args = parser.parse_args()

    buat_rekap_tren(args.kode, args.tahun_mulai, args.tahun_akhir, args.bulan, args.in_dir, args.out)
