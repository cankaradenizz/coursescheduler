#!/bin/bash
# İlk kurulum scripti — sadece bir kez çalıştırmanız yeterli.
# Terminalde: bash setup_mac.sh

set -e
cd "$(dirname "$0")"

echo "======================================"
echo "  Course Scheduler — Mac Kurulum"
echo "======================================"
echo ""

# Python 3 kontrolü
if ! command -v python3 &>/dev/null; then
    echo "HATA: Python 3 bulunamadı."
    echo "  → https://www.python.org adresinden indirip kurun."
    exit 1
fi

PY_VER=$(python3 --version 2>&1)
echo "Python: $PY_VER"
echo ""

# pip güncelle
echo "[1/3] pip güncelleniyor..."
python3 -m pip install --upgrade pip --quiet

# Bağımlılıkları kur
echo "[2/3] Paketler kuruluyor (bu birkaç dakika sürebilir)..."
python3 -m pip install -r requirements.txt

# run.command'a çalıştırma izni ver
echo "[3/3] Launcher izinleri ayarlanıyor..."
chmod +x run.command

echo ""
echo "======================================"
echo "  Kurulum tamamlandı!"
echo "======================================"
echo ""
echo "Uygulamayı başlatmak için:"
echo "  • Finder'da run.command dosyasına çift tıklayın"
echo "    (İlk açılışta: sağ tık → 'Aç')"
echo "  • veya terminalde: python3 launcher.py"
echo ""
