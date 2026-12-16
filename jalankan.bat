@echo off
chcp 65001 >nul
cd /d "%~dp0"
title Penyesuaian Stok - Streamlit

where py >nul 2>nul
if %errorlevel%==0 (
    set "PY=py"
    goto ketemu
)
where python >nul 2>nul
if %errorlevel%==0 (
    set "PY=python"
    goto ketemu
)
goto tidakada

:ketemu
echo Python yang dipakai:
%PY% --version
if errorlevel 1 goto tidakada
echo.
echo Memasang kebutuhan aplikasi (streamlit, openpyxl)...
%PY% -m pip install -r requirements.txt
if errorlevel 1 goto gagal
echo.
echo Menjalankan aplikasi. Browser akan terbuka otomatis.
echo Untuk berhenti, tekan Ctrl+C di jendela ini.
echo Kalau Streamlit menanyakan email saat pertama jalan, tekan Enter saja untuk melewatinya.
echo.
%PY% -m streamlit run app.py
pause
exit /b 0

:tidakada
echo.
echo Python belum terpasang, atau belum masuk PATH Windows.
echo.
echo Cara memperbaikinya:
echo 1. Unduh Python 3.10 atau lebih baru dari https://www.python.org/downloads/
echo 2. Saat memasang, CENTANG pilihan "Add python.exe to PATH".
echo 3. Tutup jendela ini, lalu klik dua kali jalankan.bat lagi.
echo.
pause
exit /b 1

:gagal
echo.
echo Pemasangan kebutuhan gagal. Periksa koneksi internet, lalu coba lagi.
echo Bila masih gagal, salin pesan error di atas dan kirim ke Junandia.
echo.
pause
exit /b 1
