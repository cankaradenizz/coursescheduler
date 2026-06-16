#!/bin/bash
# Mac launcher — Finder'dan çift tıklayarak çalıştırın.
# İlk kullanımda: sağ tık → "Aç" seçin (Gatekeeper uyarısını geçmek için).

cd "$(dirname "$0")"

# Python 3 kontrolü
if ! command -v python3 &>/dev/null; then
    osascript -e 'display alert "Course Scheduler" message "Python 3 bulunamadı.\n\nhttps://www.python.org adresinden indirip kurun."'
    exit 1
fi

# Bağımlılık kontrolü — eksikse otomatik kur
python3 -c "import flask, pandas, scipy, openpyxl, reportlab, webview" 2>/dev/null
if [ $? -ne 0 ]; then
    echo "Gerekli paketler kuruluyor..."
    python3 -m pip install -r requirements.txt
fi

python3 launcher.py
