@echo off
REM ============================================================
REM  BUILD SCRIPT - Membuat sticker_app.exe (jalankan di Windows)
REM ============================================================
REM  Jalankan file ini SEKALI di komputer Anda untuk menghasilkan
REM  aplikasi .exe yang bisa dibagikan ke karyawan lain.
REM ============================================================

cd /d "%~dp0"
echo.
echo ============================================
echo  Membangun BNM Sticker Generator (.exe)
echo ============================================
echo.

REM --- Cek Python ---
where python >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Python tidak ditemukan.
    echo Install Python 3.10+ dari https://www.python.org/downloads/
    echo Pastikan centang "Add Python to PATH".
    pause
    exit /b 1
)

REM --- Install dependencies + PyInstaller ---
echo [1/3] Menginstall dependencies...
python -m pip install --upgrade pip >nul
python -m pip install -r requirements.txt
python -m pip install pyinstaller
if errorlevel 1 (
    echo [ERROR] Gagal install dependencies.
    pause
    exit /b 1
)

REM --- Build .exe ---
echo.
echo [2/3] Membangun aplikasi (mungkin butuh 1-3 menit)...
python -m PyInstaller --noconfirm --onedir --windowed --name sticker_app app.py

if errorlevel 1 (
    echo [ERROR] Build gagal.
    pause
    exit /b 1
)

REM --- Salin config.json ke folder hasil ---
echo.
echo [3/3] Menyalin config.json...
copy /Y config.json "dist\sticker_app\config.json" >nul

echo.
echo ============================================
echo  SELESAI!
echo ============================================
echo.
echo Aplikasi siap ada di folder:
echo   %CD%\dist\sticker_app\
echo.
echo Yang dibagikan ke karyawan = SELURUH folder "sticker_app" tsb.
echo Karyawan tinggal double-click "sticker_app.exe" di dalamnya.
echo.
pause
