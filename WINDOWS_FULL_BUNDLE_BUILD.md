# Windows full bundle build

Goal: create a Windows package that includes the app, Python runtime, Python packages, templates/assets, and Tesseract OCR.

## Install build requirements

Install Python 3.11 or 3.12:

```bat
winget install -e --id Python.Python.3.12
```

On Windows ARM64, install the x64 Python build instead:

```bat
winget install -e --id Python.Python.3.12 --architecture x64 --force
```

If winget still leaves only Python ARM64 installed, manually install Python
3.12.10 x64:

```text
https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe
```

If Windows opens the Microsoft Store when you type `python`, disable the
`python.exe` and `python3.exe` App execution aliases in Windows Settings.

```bat
python -m pip install --upgrade pip
python -m pip install pyinstaller pillow python-docx openpyxl pdfplumber pdf2image beautifulsoup4 lxml pytesseract
python -m pip install --only-binary=:all: pymupdf==1.26.1
python -c "import zipfile; from PIL import Image; import bs4, openpyxl, fitz, pdfplumber, pytesseract, docx, lxml; print('Engine package check OK')"
```

Install Inno Setup 6 to create the installer EXE:

```bat
winget install -e --id JRSoftware.InnoSetup
```

Install Tesseract OCR:

```bat
winget install -e --id UB-Mannheim.TesseractOCR
```

Verify:

```bat
where tesseract
tesseract --version
```

Expected location:

```text
C:\Program Files\Tesseract-OCR\tesseract.exe
```

## Copy Tesseract into the app folder before building

From this app folder:

```bat
mkdir tesseract
xcopy /E /I /Y "C:\Program Files\Tesseract-OCR\*" "tesseract\"
```

You should now have:

```text
tesseract\tesseract.exe
tesseract\tessdata\eng.traineddata
```

## Build the EXE folder

```bat
python -m PyInstaller ^
  --name "Logical Group Receipt Processor" ^
  --windowed ^
  --onedir ^
  --clean ^
  --icon "assets\AppIconLGDark.ico" ^
  --add-data "assets;assets" ^
  --add-data "compile_receipts.py;." ^
  --add-data "tesseract;tesseract" ^
  --collect-all docx ^
  --collect-all PIL ^
  --collect-all bs4 ^
  --collect-all openpyxl ^
  --collect-all fitz ^
  --collect-all pymupdf ^
  --collect-all pdfplumber ^
  --collect-all pdf2image ^
  --collect-all pytesseract ^
  --collect-all lxml ^
  --hidden-import zipfile ^
  --hidden-import openpyxl.cell._writer ^
  --hidden-import openpyxl.styles ^
  --hidden-import openpyxl.utils ^
  app.py
```

The complete program folder is:

```text
dist\Logical Group Receipt Processor
```

Do not send only the EXE. Send the whole folder or zip it:

```bat
cd dist
powershell -Command "Compress-Archive -Path 'Logical Group Receipt Processor' -DestinationPath 'Logical_Group_Receipt_Processor_Windows_Full.zip' -Force"
```

The app checks bundled `tesseract\tesseract.exe` first, then falls back to system-installed Tesseract.
