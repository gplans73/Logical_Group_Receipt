@echo off
cd /d "%~dp0"
py -3 -m pip install --upgrade pip
py -3 -m pip install python-docx pillow beautifulsoup4 pymupdf pdfplumber pdf2image lxml playwright openpyxl pytesseract
py -3 -c "import zipfile; from PIL import Image; import bs4, openpyxl, fitz, pdfplumber, pytesseract, docx, lxml; print('Engine package check OK')"
if errorlevel 1 (
  echo.
  echo ERROR: One or more receipt engine packages are missing.
  pause
  exit /b 1
)
py -3 -m playwright install chromium
echo.
echo Optional but recommended for better OCR on scanned receipts:
echo Install Tesseract OCR for Windows and make sure tesseract.exe is on PATH.
echo.
echo Install complete. You can now double-click run_windows.bat
pause
