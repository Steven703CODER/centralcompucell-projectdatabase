@echo off
chcp 65001 >nul
cd /d "%~dp0"
title Situs Toko - jangan ditutup selama dipakai

where python >nul 2>nul
if errorlevel 1 (
  echo Python belum terpasang di komputer ini.
  echo Unduh dari https://www.python.org/downloads lalu centang "Add python.exe to PATH" saat memasang.
  pause
  exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
  echo Menyiapkan untuk pertama kali, mohon tunggu...
  python -m venv .venv || goto gagal
  ".venv\Scripts\python.exe" -m pip install --quiet -r requirements.txt || goto gagal
)

if not exist "data\toko.db" (
  echo Membuat database dan akun awal...
  ".venv\Scripts\python.exe" app.py init || goto gagal
  echo.
  echo Kata sandi awal tertera di atas.
  echo Setelah masuk, segera ganti lewat menu Akun saya.
  echo.
  pause
)

".venv\Scripts\python.exe" -m pip install --quiet --disable-pip-version-check -r requirements.txt >nul 2>nul

echo.
echo Situs berjalan. Buka alamat yang tertera di bawah dengan browser.
echo Untuk menghentikan, tutup jendela ini.
echo.
".venv\Scripts\python.exe" app.py
pause
exit /b 0

:gagal
echo.
echo Terjadi masalah saat menyiapkan. Foto layar ini dan kirim ke tim pengembang.
pause
exit /b 1
