@echo off
chcp 65001 >nul
title Studio Pdf by Ardiggs
cd /d "%~dp0"

echo ========================================================
echo   Studio Pdf by Ardiggs
echo ========================================================
echo.

where python >nul 2>nul
if %errorlevel% neq 0 (
    echo Python belum terpasang di komputer ini.
    echo Unduh Python 3.10+ dari https://www.python.org/downloads/
    echo Pastikan mencentang "Add Python to PATH" saat instalasi.
    pause
    exit /b 1
)

if not exist ".venv" (
    echo Menyiapkan lingkungan kerja pertama kali...
    python -m venv .venv
)

call ".venv\Scripts\activate.bat"

if not exist ".venv\.deps_ready" (
    echo Memasang komponen pendukung (Pillow, pypdf, img2pdf, pywin32)...
    python -m pip install --upgrade pip >nul 2>nul
    python -m pip install -r requirements.txt
    if %errorlevel% equ 0 (
        echo ok > ".venv\.deps_ready"
    ) else (
        echo Peringatan: sebagian komponen gagal dipasang. Aplikasi tetap dijalankan dengan komponen yang tersedia.
    )
)

echo.
echo Menjalankan aplikasi dan membuka browser...
python app.py
pause
