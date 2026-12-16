@echo off
chcp 65001 >nul
cd /d "%~dp0"
title Demo Tunnel - Penyesuaian Stok

where cloudflared >nul 2>nul
if errorlevel 1 (
    echo cloudflared belum terpasang.
    echo Pasang dulu di PowerShell: winget install --id Cloudflare.cloudflared
    echo Lalu tutup dan buka lagi jendela ini.
    pause
    exit /b 1
)

echo Pastikan aplikasi Streamlit sudah jalan di http://localhost:8501
echo (jalankan jalankan.bat di jendela lain, jangan ditutup)
echo.
set /p EMAIL=Email yang boleh membuka demo (kosongkan bila tanpa proteksi): 
echo.
if "%EMAIL%"=="" (
    echo PERINGATAN: tanpa email, siapa pun yang punya link bisa membuka demo.
    cloudflared tunnel --url http://localhost:8501
) else (
    cloudflared tunnel --url http://localhost:8501 --allowed-mail %EMAIL%
)
pause
