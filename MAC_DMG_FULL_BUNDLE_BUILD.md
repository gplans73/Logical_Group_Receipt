# Mac full bundle build

Goal: create a Mac `.app` / `.dmg` that includes the app, Python runtime, Python packages, and templates/assets.

## Install build requirements

```bash
python3 -m pip install --upgrade pip
python3 -m pip install pyinstaller pillow python-docx openpyxl pymupdf pdfplumber pdf2image beautifulsoup4 lxml pytesseract
python3 -c "import zipfile; from PIL import Image; import bs4, openpyxl, fitz, pdfplumber, pytesseract, docx, lxml; print('Engine package check OK')"
```

For OCR on Mac, install Tesseract with Homebrew:

```bash
brew install tesseract
```

## Build the Mac app

```bash
python3 -m PyInstaller \
  --name "Logical Group Receipt Processor" \
  --windowed \
  --onedir \
  --clean \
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
```

## Create the DMG

```bash
hdiutil create \
  -volname "Logical Group Receipt Processor" \
  -srcfolder "dist/Logical Group Receipt Processor.app" \
  -ov \
  -format UDZO \
  "Logical Group Receipt Processor Installer.dmg"
```

PyInstaller bundles Python and pip-installed Python packages. Bundling Tesseract itself inside a signed Mac app is possible, but more fragile because macOS signing/notarization and dynamic libraries are stricter.
