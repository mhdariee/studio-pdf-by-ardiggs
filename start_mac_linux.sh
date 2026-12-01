#!/usr/bin/env bash
set -e
cd "$(dirname "$0")"

echo "========================================================"
echo "  Studio Pdf by Ardiggs"
echo "========================================================"

if ! command -v python3 >/dev/null 2>&1; then
    echo "Python 3 belum terpasang di komputer ini."
    exit 1
fi

if [ ! -d ".venv" ]; then
    echo "Menyiapkan lingkungan kerja pertama kali..."
    python3 -m venv .venv
fi

source .venv/bin/activate

if [ ! -f ".venv/.deps_ready" ]; then
    echo "Memasang komponen pendukung (Pillow, pypdf, img2pdf)..."
    python3 -m pip install --upgrade pip >/dev/null 2>&1 || true
    if python3 -m pip install -r requirements.txt; then
        echo "ok" > .venv/.deps_ready
    else
        echo "Peringatan: sebagian komponen gagal dipasang. Aplikasi tetap dijalankan dengan komponen yang tersedia."
    fi
fi

python3 app.py
