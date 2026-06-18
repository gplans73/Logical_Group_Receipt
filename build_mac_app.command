#!/bin/bash

PROJECT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$PROJECT_DIR"

set -e

APP_NAME="Logical Group Receipt Processor"
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
DIST_DIR="$SCRIPT_DIR/dist"
BUILD_DIR="$SCRIPT_DIR/build"
DMG_BUILD_DIR="$SCRIPT_DIR/dmg_build"
DMG_NAME="$APP_NAME Installer.dmg"
DMG_PATH="$SCRIPT_DIR/$DMG_NAME"

echo "======================================"
echo "Building $APP_NAME for macOS"
echo "======================================"
echo ""
echo "Project folder:"
echo "$SCRIPT_DIR"
echo ""

cd "$SCRIPT_DIR"

echo "Checking Python..."
python3 --version

echo ""
echo "Installing / updating build dependencies..."
python3 -m pip install --upgrade pip
python3 -m pip install pyinstaller python-docx pillow beautifulsoup4 pymupdf pdfplumber pdf2image lxml playwright openpyxl pytesseract
python3 - <<'PY'
import zipfile
from PIL import Image
import bs4, openpyxl, fitz, pdfplumber, pytesseract, docx, lxml
print("Engine package check OK")
PY

echo ""
echo "Installing Playwright Chromium..."
python3 -m playwright install chromium

echo ""
echo "Cleaning old build folders..."
rm -rf "$DIST_DIR"
rm -rf "$BUILD_DIR"
rm -rf "$DMG_BUILD_DIR"
rm -f "$DMG_PATH"

echo ""

PROJECT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$PROJECT_DIR"
echo "Creating app icon from assets/AppIconLGDark.png..."
ICONSET_DIR="$PROJECT_DIR/AppIcon.iconset"
rm -rf "$ICONSET_DIR"
mkdir -p "$ICONSET_DIR"

python3 - <<'PY'
from pathlib import Path
from PIL import Image
root = Path.cwd()
src = root / "assets" / "AppIconLGDark.png"
iconset = root / "AppIcon.iconset"
img = Image.open(src).convert("RGBA")
sizes = [
    (16, "icon_16x16.png"),
    (32, "icon_16x16@2x.png"),
    (32, "icon_32x32.png"),
    (64, "icon_32x32@2x.png"),
    (128, "icon_128x128.png"),
    (256, "icon_128x128@2x.png"),
    (256, "icon_256x256.png"),
    (512, "icon_256x256@2x.png"),
    (512, "icon_512x512.png"),
    (1024, "icon_512x512@2x.png"),
]
for size, name in sizes:
    img.resize((size, size)).save(iconset / name)
PY

if command -v iconutil >/dev/null 2>&1; then
  iconutil -c icns "$ICONSET_DIR" -o "$PROJECT_DIR/AppIcon.icns"
  ICON_ARG=(--icon "$PROJECT_DIR/AppIcon.icns")
else
  echo "iconutil not found; building without custom icon."
  ICON_ARG=()
fi

echo "Building .app with PyInstaller..."

python3 -m PyInstaller \
  --windowed \
  --name "$APP_NAME" \
  --add-data "compile_receipts.py:." \
  --add-data "README.txt:." \
  --add-data "assets:assets" \
  --collect-all "docx" \
  --collect-all "PIL" \
  --collect-all "bs4" \
  --collect-all "openpyxl" \
  --collect-all "fitz" \
  --collect-all "pymupdf" \
  --collect-all "pdfplumber" \
  --collect-all "pdf2image" \
  --collect-all "pytesseract" \
  --collect-all "lxml" \
  --hidden-import "zipfile" \
  --hidden-import "openpyxl.cell._writer" \
  --hidden-import "openpyxl.styles" \
  --hidden-import "openpyxl.utils" \
  app.py

echo ""
echo "Creating DMG staging folder..."
mkdir -p "$DMG_BUILD_DIR"

cp -R "$DIST_DIR/$APP_NAME.app" "$DMG_BUILD_DIR/"

echo ""
echo "Adding Applications shortcut..."
ln -s /Applications "$DMG_BUILD_DIR/Applications"

echo ""
echo "Creating DMG..."
hdiutil create \
  -volname "$APP_NAME" \
  -srcfolder "$DMG_BUILD_DIR" \
  -ov \
  -format UDZO \
  "$DMG_PATH"

echo ""
echo "======================================"
echo "Done."
echo "DMG created:"
echo "$DMG_PATH"
echo "======================================"
echo ""

open "$SCRIPT_DIR"

read -p "Press Enter to close..."
