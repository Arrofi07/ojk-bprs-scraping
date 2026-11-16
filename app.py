"""
CLI sederhana untuk aplikasi pengunduh + preprocessor laporan BPRS.

Contoh:
    python app.py download --kode 620002 --nama "PT Bank Perekonomian Rakyat Syariah Amanah Rabbaniah" \
        --tahun-mulai 2017 --tahun-akhir 2025

    python app.py preprocess --kode 620002 --tahun-mulai 2017 --tahun-akhir 2025
"""

import argparse

from downloader import BULAN_TRIWULAN_VALID, unduh_laporan
from preprocessor import buat_rekap_tren


def main():
    parser = argparse.ArgumentParser(description="Unduh & olah laporan keuangan publikasi BPRS dari OJK")
    sub = parser.add_subparsers(dest="aksi", required=True)

    p_download = sub.add_parser("download", help="Unduh laporan per periode dari OJK")
    p_download.add_argument("--kode", required=True, help="Kode BPRS")
    p_download.add_argument("--nama", required=True,
                             help="Nama resmi BPRS sesuai data OJK (wajib sama persis)")
    p_download.add_argument("--tahun-mulai", type=int, required=True)
    p_download.add_argument("--tahun-akhir", type=int, required=True)
    p_download.add_argument("--bulan", type=int, nargs="+", default=list(BULAN_TRIWULAN_VALID),
                             help="Daftar bulan triwulanan (pilihan: 3 6 9 12)")
    p_download.add_argument("--out-dir", default="downloads",
                             help="Folder output (subfolder per tahun dibuat otomatis)")

    p_preprocess = sub.add_parser("preprocess", help="Gabungkan hasil download menjadi rekap tren")
    p_preprocess.add_argument("--kode", required=True, help="Kode BPRS")
    p_preprocess.add_argument("--tahun-mulai", type=int, required=True)
    p_preprocess.add_argument("--tahun-akhir", type=int, required=True)
    p_preprocess.add_argument("--bulan", type=int, nargs="+", default=list(BULAN_TRIWULAN_VALID))
    p_preprocess.add_argument("--in-dir", default="downloads",
                               help="Folder tempat file hasil download berada (berisi subfolder per tahun)")
    p_preprocess.add_argument("--out", default=None)

    args = parser.parse_args()

    if args.aksi == "download":
        unduh_laporan(args.kode, args.nama, args.tahun_mulai, args.tahun_akhir, args.bulan, args.out_dir)
    elif args.aksi == "preprocess":
        buat_rekap_tren(args.kode, args.tahun_mulai, args.tahun_akhir, args.bulan, args.in_dir, args.out)


if __name__ == "__main__":
    main()
