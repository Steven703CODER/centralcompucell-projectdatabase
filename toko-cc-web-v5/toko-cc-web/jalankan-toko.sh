#!/usr/bin/env bash
# Untuk macOS atau Linux. Windows memakai jalankan-toko.bat.
set -e
cd "$(dirname "$0")"
if [ ! -x .venv/bin/python ]; then
  echo "Menyiapkan untuk pertama kali, mohon tunggu..."
  python3 -m venv .venv
  .venv/bin/python -m pip install --quiet -r requirements.txt
fi
if [ ! -f data/toko.db ]; then
  .venv/bin/python app.py init
  echo
  read -r -p "Kata sandi awal tertera di atas. Segera ganti lewat menu Akun saya. Tekan Enter untuk lanjut. " _
fi
.venv/bin/python -m pip install --quiet --disable-pip-version-check -r requirements.txt >/dev/null 2>&1 || true
exec .venv/bin/python app.py
