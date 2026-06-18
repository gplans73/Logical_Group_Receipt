#!/bin/bash
cd "$(dirname "$0")"
python3 -m pip install --upgrade pip
python3 -m pip install python-docx pillow beautifulsoup4 pymupdf pdfplumber pdf2image lxml playwright openpyxl pytesseract
python3 - <<'PY'
import zipfile
from PIL import Image
import bs4, openpyxl, fitz, pdfplumber, pytesseract, docx, lxml
print("Engine package check OK")
PY
if [ $? -ne 0 ]; then
  echo ""
  echo "ERROR: One or more receipt engine packages are missing."
  read -p "Press Enter to close..."
  exit 1
fi
python3 -m playwright install chromium
echo ""
echo "Optional but recommended for better OCR on scanned receipts:"
echo "  brew install tesseract"
echo ""
echo "Install complete. You can now double-click: Logical Group Receipt Processor.command"
read -p "Press Enter to close..."
