@echo off
chcp 65001 >nul
title Sobat Pengadaan - Roadmap & Action Tracker
cd /d "%~dp0"

echo ========================================================
echo   SOBAT PENGADAAN - ROADMAP ^& ACTION TRACKER
echo ========================================================
echo.

where python >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python tidak ditemukan di PATH.
    echo Silakan instal Python terlebih dahulu atau periksa PATH Anda.
    pause
    exit /b 1
)

python -c "import streamlit" >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Modul 'streamlit' belum terpasang di Python ini.
    echo Jalankan perintah: pip install streamlit pandas plotly openpyxl
    pause
    exit /b 1
)

echo Menjalankan aplikasi Sobat Pengadaan Roadmap...
echo Browser akan terbuka otomatis (tekan Ctrl+C di jendela ini untuk menghentikan server).
echo.
python -m streamlit run "app_roadmap.py"

if errorlevel 1 (
    echo.
    echo [ERROR] Aplikasi berhenti dengan kode kesalahan %errorlevel%.
    pause
)
