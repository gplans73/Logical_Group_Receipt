#!/bin/bash
set -e
cd "$(dirname "$0")/.."

echo ""
echo "============================================================"
echo "Logical Group Receipt Processor - Mac App and DMG Builder"
echo "============================================================"
echo ""

python3 -m pip install --upgrade pip
python3 -m pip install pyinstaller pillow python-docx openpyxl pymupdf pdfplumber pdf2image beautifulsoup4 lxml pytesseract
python3 - <<'PY'
import zipfile
from PIL import Image
import bs4, openpyxl, fitz, pdfplumber, pytesseract, docx, lxml
print("Engine package check OK")
PY

if ! command -v tesseract >/dev/null 2>&1; then
  echo "Tesseract is missing. Installing with Homebrew..."
  brew install tesseract
fi

if [ ! -f "assets/AppIconLGDark.icns" ]; then
  echo "Creating Mac icon..."
  rm -rf icon.iconset
  mkdir -p icon.iconset
  sips -z 16 16     assets/AppIconLGDark.png --out icon.iconset/icon_16x16.png >/dev/null
  sips -z 32 32     assets/AppIconLGDark.png --out icon.iconset/icon_16x16@2x.png >/dev/null
  sips -z 32 32     assets/AppIconLGDark.png --out icon.iconset/icon_32x32.png >/dev/null
  sips -z 64 64     assets/AppIconLGDark.png --out icon.iconset/icon_32x32@2x.png >/dev/null
  sips -z 128 128   assets/AppIconLGDark.png --out icon.iconset/icon_128x128.png >/dev/null
  sips -z 256 256   assets/AppIconLGDark.png --out icon.iconset/icon_128x128@2x.png >/dev/null
  sips -z 256 256   assets/AppIconLGDark.png --out icon.iconset/icon_256x256.png >/dev/null
  sips -z 512 512   assets/AppIconLGDark.png --out icon.iconset/icon_256x256@2x.png >/dev/null
  sips -z 512 512   assets/AppIconLGDark.png --out icon.iconset/icon_512x512.png >/dev/null
  sips -z 1024 1024 assets/AppIconLGDark.png --out icon.iconset/icon_512x512@2x.png >/dev/null
  iconutil -c icns icon.iconset -o assets/AppIconLGDark.icns
  rm -rf icon.iconset
fi

echo "Building Mac app..."
rm -rf build dist "Logical Group Receipt Processor.spec"
python3 -m PyInstaller \
  --noconfirm \
  --name "Logical Group Receipt Processor" \
  --windowed \
  --onedir \
  --clean \
  --osx-bundle-identifier "ca.logicalgroup.receiptprocessor" \
  --icon "assets/AppIconLGDark.icns" \
  --add-data "assets:assets" \
  --add-data "compile_receipts.py:." \
  --collect-all docx \
  --collect-all PIL \
  --collect-all bs4 \
  --collect-all openpyxl \
  --collect-all fitz \
  --collect-all pymupdf \
  --collect-all pdfplumber \
  --collect-all pdf2image \
  --collect-all pytesseract \
  --collect-all lxml \
  --hidden-import zipfile \
  --hidden-import openpyxl.cell._writer \
  --hidden-import openpyxl.styles \
  --hidden-import openpyxl.utils \
  app.py

echo "Cleaning Mac app attributes and signing locally..."
xattr -cr "dist/Logical Group Receipt Processor.app" 2>/dev/null || true
codesign --force --deep --sign - "dist/Logical Group Receipt Processor.app"

echo "Creating DMG..."
rm -f "Installer/Logical_Group_Receipt_Processor_Mac_Installer.dmg"
hdiutil create \
  -volname "Logical Group Receipt Processor" \
  -srcfolder "dist/Logical Group Receipt Processor.app" \
  -ov \
  -format UDZO \
  "Installer/Logical_Group_Receipt_Processor_Mac_Installer.dmg"
xattr -cr "Installer/Logical_Group_Receipt_Processor_Mac_Installer.dmg" 2>/dev/null || true

mkdir -p "Installer/To Upload To Update Server"
cp -f "Installer/latest.json" "Installer/To Upload To Update Server/latest.json"
cp -f "Installer/Logical_Group_Receipt_Processor_Mac_Installer.dmg" "Installer/To Upload To Update Server/Logical_Group_Receipt_Processor_Mac_Installer.dmg"

echo ""
echo "Done."
echo "Final upload folder:"
echo "$(pwd)/Installer/To Upload To Update Server"
echo ""
