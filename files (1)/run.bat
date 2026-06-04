@echo off
REM ===========================================
REM  BNM Sticker Generator - Launcher (Windows)
REM ===========================================
cd /d "%~dp0"

REM Cari Python di PATH
where python >nul 2>nul
if errorlevel 1 (
    echo Python tidak ditemukan di PATH.
    echo Silakan install Python 3.10+ dari https://www.python.org/downloads/
    echo Pastikan centang "Add Python to PATH" saat install.
    pause
    exit /b 1
)

REM Install dependencies kalau belum ada
python -c "import openpyxl, reportlab" >nul 2>nul
if errorlevel 1 (
    echo Menginstall dependencies pertama kali...
    python -m pip install -r requirements.txt
    if errorlevel 1 (
        echo Gagal install dependencies.
        pause
        exit /b 1
    )
)

REM Jalankan aplikasi
python app.py
