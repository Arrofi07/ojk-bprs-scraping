#!/usr/bin/env bash
# Bungkus gui.py menjadi satu file executable standalone (tidak perlu Python
# terpasang untuk menjalankannya) menggunakan PyInstaller.
#
# PENTING: hasil build HANYA berjalan di OS yang sama dengan tempat script ini
# dijalankan (build di Mac -> binary/.app Mac, build di Windows -> .exe
# Windows). Untuk mendapatkan kedua versi, jalankan script ini di masing-
# masing OS, atau pakai CI (misal GitHub Actions matrix: macos-latest +
# windows-latest).
set -euo pipefail

cd "$(dirname "$0")"

python3 -m pip install --quiet --upgrade pip
python3 -m pip install --quiet -r requirements.txt pyinstaller

pyinstaller --onefile --windowed --name "OJK-BPRS-Downloader" --noconfirm gui.py

echo ""
echo "Build selesai. Binary ada di: dist/OJK-BPRS-Downloader"
