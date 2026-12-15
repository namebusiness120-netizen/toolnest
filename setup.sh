#!/usr/bin/env bash
# One-time setup for GitHub Codespaces (or any Debian/Ubuntu machine).
# Usage:  bash setup.sh
set -e
cd "$(dirname "$0")"

echo "==> System tools install ho rahe hain (5-10 minute lag sakte hain)..."
sudo apt-get update
sudo apt-get install -y --no-install-recommends \
  libreoffice-writer libreoffice-calc libreoffice-impress \
  qpdf ghostscript ffmpeg poppler-utils imagemagick tesseract-ocr tesseract-ocr-eng tesseract-ocr-hin \
  fonts-liberation fonts-dejavu-core fonts-noto-core \
  fonts-crosextra-carlito fonts-crosextra-caladea python3 python3-pip

echo "==> Python libraries (PDF to Word / Excel)..."
python3 -m pip install -r server/requirements.txt || python3 -m pip install --break-system-packages -r server/requirements.txt

echo "==> Node modules install ho rahe hain..."
(cd server && npm install --no-audit --no-fund)

echo
echo "Done. Ab server chalane ke liye:  cd server && npm start"
