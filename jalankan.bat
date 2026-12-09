@echo off
setlocal EnableExtensions
cd /d "%~dp0"
title Cek Rating Counterparty

echo ==========================================
echo   CEK RATING COUNTERPARTY
echo ==========================================
echo.

if not exist "app.py" (
    echo [ERROR] app.py tidak ditemukan. Letakkan file ini di folder aplikasi.
    goto :error
)
if not exist "requirements.txt" (
    echo [ERROR] requirements.txt tidak ditemukan.
    goto :error
)

set "VENV_PY=%~dp0.venv\Scripts\python.exe"
if exist "%VENV_PY%" (
    "%VENV_PY%" -c "import sys; sys.exit(0 if sys.version_info >= (3,10) else 1)" >nul 2>&1
    if not errorlevel 1 goto :dependencies
    echo [ERROR] Virtual environment rusak atau versi Python terlalu lama.
    echo Hapus folder .venv di folder aplikasi, lalu jalankan kembali.
    goto :error
)

echo [1/3] Menyiapkan virtual environment...
py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3,10) else 1)" >nul 2>&1
if not errorlevel 1 (
    py -3 -m venv ".venv"
    if errorlevel 1 goto :error
    goto :dependencies
)
python -c "import sys; sys.exit(0 if sys.version_info >= (3,10) else 1)" >nul 2>&1
if not errorlevel 1 (
    python -m venv ".venv"
    if errorlevel 1 goto :error
    goto :dependencies
)
echo [ERROR] Python 3.10 atau lebih baru belum terdeteksi.
echo Instal Python dari https://www.python.org/downloads/windows/
echo Centang Add Python to PATH ketika instalasi.
goto :error

:dependencies
echo [2/3] Memeriksa dependensi...
if exist ".venv\requirements.installed.txt" (
    fc /b "requirements.txt" ".venv\requirements.installed.txt" >nul 2>&1
    if not errorlevel 1 (
        "%VENV_PY%" -c "import streamlit, pandas, openpyxl, requests, bs4, lxml.etree, pdfplumber, pypdf" >nul 2>&1
        if not errorlevel 1 goto :run
set "RATING_MODE=local"
    )
)
echo Memasang dependensi. Koneksi internet diperlukan.
"%VENV_PY%" -m pip install -r "requirements.txt"
if errorlevel 1 goto :error
copy /y "requirements.txt" ".venv\requirements.installed.txt" >nul

:run
set "RATING_MODE=local"
echo [3/3] Menjalankan aplikasi...
echo Browser akan terbuka otomatis. Jangan tutup jendela ini.
echo Jika browser tidak terbuka, lihat Local URL yang muncul di bawah.
echo Tekan Ctrl+C untuk menghentikan aplikasi.
echo.
"%VENV_PY%" -m streamlit run "app.py" --server.address localhost --server.headless false
if errorlevel 1 goto :error
exit /b 0

:error
echo.
echo Aplikasi belum berhasil dijalankan. Periksa pesan error di atas.
pause
exit /b 1
