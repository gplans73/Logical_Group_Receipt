@echo off
setlocal EnableExtensions EnableDelayedExpansion
title Logical Group Receipt Processor - Windows EXE and Installer Builder

echo.
echo ============================================================
echo Logical Group Receipt Processor - Windows Build Helper
echo ============================================================
echo.

set "ORIGINAL_DIR=%~dp0"
set "LOCAL_ROOT=C:\LogicalGroup\Builds"
set "LOCAL_PROJECT=%LOCAL_ROOT%\Logical_Group_Receipt_Processor_v5_8_71_easy_installer_folder"
set "PYTHON_X64_DIR=C:\LogicalGroup\Python312x64"
set "PYTHON_X64_EXE=%PYTHON_X64_DIR%\python.exe"

rem ------------------------------------------------------------------
rem CRITICAL:
rem Build from a short local path. OneDrive, Mac shares, and deeply nested
rem folders can make PyInstaller fail while copying bundled assets.
rem ------------------------------------------------------------------

for %%I in ("%ORIGINAL_DIR%\..") do set "SOURCE_PROJECT=%%~fI"
echo %SOURCE_PROJECT% | findstr /I /B /C:"%LOCAL_PROJECT%" >nul
if errorlevel 1 (
  echo Build source folder:
  echo %SOURCE_PROJECT%
  echo.
  echo Copying to short local build folder:
  echo %LOCAL_PROJECT%
  echo.

  if not exist "%LOCAL_ROOT%" mkdir "%LOCAL_ROOT%"
  if exist "%LOCAL_PROJECT%" rmdir /S /Q "%LOCAL_PROJECT%"

  robocopy "%SOURCE_PROJECT%" "%LOCAL_PROJECT%" /E /XD build dist __pycache__ /XF *.pyc
  if errorlevel 8 (
    echo.
    echo ERROR: Copy to the local build folder failed.
    echo.
    echo Manual fallback:
    echo 1. Copy the whole project folder to:
    echo    %LOCAL_PROJECT%
    echo 2. Run:
    echo    %LOCAL_PROJECT%\Installer\BUILD_WINDOWS_EXE_INSTALLER.bat
    pause
    exit /b 1
  )

  echo.
  echo Restarting the build from the short local folder...
  echo.
  cd /d "%LOCAL_PROJECT%\Installer"
  call "BUILD_WINDOWS_EXE_INSTALLER.bat"
  exit /b %errorlevel%
)

for %%I in ("%ORIGINAL_DIR%\..") do set "PROJECT_DIR=%%~fI"
cd /d "%PROJECT_DIR%" || (
  echo ERROR: Could not change to project folder:
  echo %PROJECT_DIR%
  pause
  exit /b 1
)

echo Project folder:
echo %CD%
echo.

if not exist "app.py" (
  echo ERROR: app.py was not found in:
  echo %CD%
  echo.
  echo Manual fallback:
  echo 1. Copy the whole extracted project folder to:
  echo    %LOCAL_PROJECT%
  echo 2. Run:
  echo    %LOCAL_PROJECT%\Installer\BUILD_WINDOWS_EXE_INSTALLER.bat
  pause
  exit /b 1
)

echo Checking Python 3...
set "PYTHON_CMD="

if /I "%PROCESSOR_ARCHITECTURE%"=="ARM64" (
  echo Windows ARM64 detected. Looking for Python 3.12 x64 for package compatibility...
  call :FindX64Python

  if not defined PYTHON_CMD (
    echo.
    echo Python x64 was not found. Trying winget install...
    winget install -e --id Python.Python.3.12 --architecture x64 --force
    call :FindX64Python
  )

  if not defined PYTHON_CMD (
    echo.
    echo Winget did not expose Python x64. Installing official Python 3.12.10 x64 to:
    echo %PYTHON_X64_DIR%
    powershell -NoProfile -ExecutionPolicy Bypass -Command "$url='https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe'; $out=Join-Path $env:TEMP 'python-3.12.10-amd64.exe'; Invoke-WebRequest -Uri $url -OutFile $out; Start-Process -FilePath $out -ArgumentList '/quiet InstallAllUsers=0 TargetDir=\"C:\LogicalGroup\Python312x64\" Include_launcher=0 Include_pip=1 Include_test=0 Shortcuts=0' -Wait"
    call :FindX64Python
  )

  if defined PYTHON_CMD (
    echo Python x64 found:
    %PYTHON_CMD% -c "import sys, platform; print(sys.executable); print(platform.machine())"
  )

  if not defined PYTHON_CMD (
    echo.
    echo ERROR: This Windows ARM64 computer still does not have usable Python x64.
    echo PyMuPDF does not provide the needed prebuilt package for Python ARM64.
    echo.
    echo Manually install this exact file:
    echo   https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe
    echo.
    echo Use a custom install location:
    echo   %PYTHON_X64_DIR%
    echo.
    echo It must be the Windows installer ^(64-bit^), not the ARM64 installer.
    echo.
    pause
    exit /b 1
  )
)

if not defined PYTHON_CMD (
  py -3 -c "import sys" >nul 2>nul
  if not errorlevel 1 set "PYTHON_CMD=py -3"
)

if not defined PYTHON_CMD (
  python -c "import sys" >nul 2>nul
  if not errorlevel 1 set "PYTHON_CMD=python"
)

if not defined PYTHON_CMD (
  python3 -c "import sys" >nul 2>nul
  if not errorlevel 1 set "PYTHON_CMD=python3"
)

if not defined PYTHON_CMD (
  echo.
  echo ERROR: Python 3 was not found.
  echo.
  echo Install Python 3.11 or 3.12 for Windows, then run this BAT again.
  echo During install, check: Add python.exe to PATH
  echo.
  echo Easy install command:
  echo   winget install -e --id Python.Python.3.12
  echo.
  echo On Windows ARM64, install the x64 Python build:
  echo   winget install -e --id Python.Python.3.12 --architecture x64 --force
  echo.
  echo If Windows opens the Microsoft Store instead, disable:
  echo   Settings ^> Apps ^> Advanced app settings ^> App execution aliases
  echo   Turn off python.exe and python3.exe
  echo.
  pause
  exit /b 1
)

echo Using Python:
%PYTHON_CMD% -c "import sys; print(sys.executable)"
echo.

echo Installing/updating Python requirements...
%PYTHON_CMD% -m pip install --upgrade pip
if errorlevel 1 (
  echo ERROR: Could not update pip.
  pause
  exit /b 1
)
%PYTHON_CMD% -m pip install pyinstaller pillow python-docx openpyxl pdfplumber pdf2image beautifulsoup4 lxml pytesseract
if errorlevel 1 (
  echo ERROR: Could not install Python build requirements.
  pause
  exit /b 1
)

rem PyMuPDF 1.27+ may try to compile from source on Windows ARM64.
rem Use a prebuilt wheel so Visual Studio build tools are not required.
%PYTHON_CMD% -m pip install --only-binary=:all: pymupdf==1.26.1
if errorlevel 1 (
  echo ERROR: Could not install the prebuilt PyMuPDF package.
  echo On Windows ARM64, install Python 3.12 x64 and rerun this BAT:
  echo   winget install -e --id Python.Python.3.12 --architecture x64 --force
  pause
  exit /b 1
)

echo.
echo Verifying receipt engine Python packages...
%PYTHON_CMD% -c "import zipfile; from PIL import Image; import bs4, openpyxl, fitz, pdfplumber, pytesseract, docx, lxml; print('Engine package check OK')"
if errorlevel 1 (
  echo ERROR: One or more receipt engine packages are missing.
  pause
  exit /b 1
)

echo.
echo Checking Tesseract...
if exist "C:\Program Files\Tesseract-OCR\tesseract.exe" (
  echo Found Tesseract in Program Files.
  if not exist "tesseract" mkdir "tesseract"
  xcopy /E /I /Y "C:\Program Files\Tesseract-OCR\*" "tesseract\" >nul
) else (
  echo Tesseract was not found at C:\Program Files\Tesseract-OCR\tesseract.exe
  echo Trying winget install...
  winget install -e --id UB-Mannheim.TesseractOCR
  if exist "C:\Program Files\Tesseract-OCR\tesseract.exe" (
    if not exist "tesseract" mkdir "tesseract"
    xcopy /E /I /Y "C:\Program Files\Tesseract-OCR\*" "tesseract\" >nul
  ) else (
    echo WARNING: Tesseract still not found. OCR may be weaker.
  )
)

echo.
echo Creating Windows icon...
%PYTHON_CMD% -c "from PIL import Image; import pathlib; p=pathlib.Path('assets/AppIconLGDark.png'); img=Image.open(p); img.save('assets/AppIconLGDark.ico', sizes=[(256,256),(128,128),(64,64),(48,48),(32,32),(16,16)])"
if errorlevel 1 (
  echo ERROR: Could not create Windows icon.
  pause
  exit /b 1
)

echo.
echo Building Windows app folder with PyInstaller...
if exist build rmdir /S /Q build
if exist dist rmdir /S /Q dist
if exist "Logical Group Receipt Processor.spec" del /Q "Logical Group Receipt Processor.spec"
%PYTHON_CMD% -m PyInstaller ^
  --noconfirm ^
  --name "Logical Group Receipt Processor" ^
  --windowed ^
  --onedir ^
  --clean ^
  --noupx ^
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

if errorlevel 1 (
  echo.
  echo ERROR: PyInstaller build failed.
  pause
  exit /b 1
)

if not exist "dist\Logical Group Receipt Processor\_internal\base_library.zip" (
  echo.
  echo ERROR: PyInstaller did not create the embedded Python runtime.
  echo Missing: dist\Logical Group Receipt Processor\_internal\base_library.zip
  pause
  exit /b 1
)

if not exist "dist\Logical Group Receipt Processor\_internal\python*.dll" (
  echo.
  echo WARNING: Could not find python*.dll in _internal. The app may not start.
  echo Contents of _internal:
  dir "dist\Logical Group Receipt Processor\_internal"
)

echo.
echo Creating portable ZIP in Installer folder...
powershell -NoProfile -ExecutionPolicy Bypass -Command "if (Test-Path 'Installer\Logical_Group_Receipt_Processor_Windows_Portable.zip') { Remove-Item 'Installer\Logical_Group_Receipt_Processor_Windows_Portable.zip' -Force }; Compress-Archive -Path 'dist\Logical Group Receipt Processor' -DestinationPath 'Installer\Logical_Group_Receipt_Processor_Windows_Portable.zip' -Force"

echo.
echo Looking for Inno Setup command-line compiler...
set "ISCC="
set "COMPIL32="
call :FindInnoSetup

if not defined ISCC if not defined COMPIL32 (
  echo.
  echo Inno Setup compiler was not found. Trying winget install...
  winget install -e --id JRSoftware.InnoSetup
  call :FindInnoSetup
)

set "ISS_FILE=Installer\Logical_Group_Receipt_Processor_Setup.iss"

if defined ISCC (
  echo.
  echo Found ISCC command-line compiler:
  echo !ISCC!
  echo.
  echo Compiling Windows installer automatically...
  "!ISCC!" /Q "!ISS_FILE!"
  if errorlevel 1 (
    echo.
    echo ERROR: Inno command-line compile failed.
    pause
    exit /b 1
  )
) else if defined COMPIL32 (
  echo.
  echo ISCC.exe was not found, but Compil32.exe was found:
  echo !COMPIL32!
  echo.
  echo Compiling Windows installer automatically with Compil32.exe /cc...
  "!COMPIL32!" /cc "!ISS_FILE!"
  if errorlevel 1 (
    echo.
    echo ERROR: Inno GUI compiler command-line compile failed.
    pause
    exit /b 1
  )
) else (
  echo.
  echo ERROR: Inno Setup compiler was not found.
  echo.
  echo The build already tried to install Inno Setup 6 with:
  echo   winget install -e --id JRSoftware.InnoSetup
  echo.
  echo Manual install:
  echo   https://jrsoftware.org/isdl.php
  echo.
  pause
  exit /b 1
)

if not exist "Installer\Logical_Group_Receipt_Processor_Setup.exe" (
  echo.
  echo ERROR: Inno finished but the installer EXE was not found here:
  echo %CD%\Installer\Logical_Group_Receipt_Processor_Setup.exe
  echo.
  pause
  exit /b 1
)

echo.
echo Windows installer created:
echo %CD%\Installer\Logical_Group_Receipt_Processor_Setup.exe

echo.
echo Copying upload files...
if not exist "Installer\To Upload To Update Server" mkdir "Installer\To Upload To Update Server"
copy /Y "Installer\latest.json" "Installer\To Upload To Update Server\latest.json" >nul

if exist "Installer\Logical_Group_Receipt_Processor_Setup.exe" (
  copy /Y "Installer\Logical_Group_Receipt_Processor_Setup.exe" "Installer\To Upload To Update Server\Logical_Group_Receipt_Processor_Setup.exe" >nul
)
if exist "Installer\Logical_Group_Receipt_Processor_Mac_Installer.dmg" (
  copy /Y "Installer\Logical_Group_Receipt_Processor_Mac_Installer.dmg" "Installer\To Upload To Update Server\Logical_Group_Receipt_Processor_Mac_Installer.dmg" >nul
)

echo.
echo ============================================================
echo Done.
echo.
echo Build folder:
echo %CD%
echo.
echo Upload folder:
echo %CD%\Installer\To Upload To Update Server
echo ============================================================
echo.
pause
exit /b 0

:FindX64Python
set "PYTHON_CMD="
if exist "%PYTHON_X64_EXE%" (
  "%PYTHON_X64_EXE%" -c "import sysconfig; assert sysconfig.get_platform().lower() == 'win-amd64'" >nul 2>nul
  if not errorlevel 1 (
    set PYTHON_CMD="%PYTHON_X64_EXE%"
    exit /b 0
  )
)
py -3.12-64 -c "import sysconfig; assert sysconfig.get_platform().lower() == 'win-amd64'" >nul 2>nul
if not errorlevel 1 (
  set "PYTHON_CMD=py -3.12-64"
  exit /b 0
)
if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" (
  "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" -c "import sysconfig; assert sysconfig.get_platform().lower() == 'win-amd64'" >nul 2>nul
  if not errorlevel 1 (
    set PYTHON_CMD="%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
    exit /b 0
  )
)
if exist "%ProgramFiles%\Python312\python.exe" (
  "%ProgramFiles%\Python312\python.exe" -c "import sysconfig; assert sysconfig.get_platform().lower() == 'win-amd64'" >nul 2>nul
  if not errorlevel 1 (
    set PYTHON_CMD="%ProgramFiles%\Python312\python.exe"
    exit /b 0
  )
)
if exist "%ProgramFiles(x86)%\Python312\python.exe" (
  "%ProgramFiles(x86)%\Python312\python.exe" -c "import sysconfig; assert sysconfig.get_platform().lower() == 'win-amd64'" >nul 2>nul
  if not errorlevel 1 (
    set PYTHON_CMD="%ProgramFiles(x86)%\Python312\python.exe"
    exit /b 0
  )
)
exit /b 0

:FindInnoSetup
set "ISCC="
set "COMPIL32="
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if not defined ISCC if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if not defined ISCC if exist "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" set "ISCC=%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe"

if exist "%ProgramFiles(x86)%\Inno Setup 6\Compil32.exe" set "COMPIL32=%ProgramFiles(x86)%\Inno Setup 6\Compil32.exe"
if not defined COMPIL32 if exist "%ProgramFiles%\Inno Setup 6\Compil32.exe" set "COMPIL32=%ProgramFiles%\Inno Setup 6\Compil32.exe"
if not defined COMPIL32 if exist "%LOCALAPPDATA%\Programs\Inno Setup 6\Compil32.exe" set "COMPIL32=%LOCALAPPDATA%\Programs\Inno Setup 6\Compil32.exe"

if not defined ISCC if exist "%USERPROFILE%\Desktop\Inno Setup 6\Inno Setup Compiler.lnk" (
  for /f "usebackq delims=" %%P in (`powershell -NoProfile -ExecutionPolicy Bypass -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut($env:USERPROFILE + '\Desktop\Inno Setup 6\Inno Setup Compiler.lnk'); $p=$s.TargetPath; if($p){Write-Output $p}"`) do (
    echo %%P | findstr /I /C:"ISCC.exe" >nul
    if not errorlevel 1 set "ISCC=%%P"
    echo %%P | findstr /I /C:"Compil32.exe" >nul
    if not errorlevel 1 set "COMPIL32=%%P"
    for %%D in ("%%~dpP.") do (
      if not defined ISCC if exist "%%~fD\ISCC.exe" set "ISCC=%%~fD\ISCC.exe"
      if not defined COMPIL32 if exist "%%~fD\Compil32.exe" set "COMPIL32=%%~fD\Compil32.exe"
    )
  )
)

if not defined ISCC if exist "%USERPROFILE%\Desktop\Inno Setup 6\ISCC.exe" set "ISCC=%USERPROFILE%\Desktop\Inno Setup 6\ISCC.exe"
if not defined COMPIL32 if exist "%USERPROFILE%\Desktop\Inno Setup 6\Compil32.exe" set "COMPIL32=%USERPROFILE%\Desktop\Inno Setup 6\Compil32.exe"

if not defined ISCC (
  for /f "delims=" %%P in ('where /r "%LOCALAPPDATA%\Programs" ISCC.exe 2^>nul') do if not defined ISCC set "ISCC=%%P"
)
if not defined ISCC (
  for /f "delims=" %%P in ('where /r "%ProgramFiles(x86)%" ISCC.exe 2^>nul') do if not defined ISCC set "ISCC=%%P"
)
if not defined ISCC (
  for /f "delims=" %%P in ('where /r "%ProgramFiles%" ISCC.exe 2^>nul') do if not defined ISCC set "ISCC=%%P"
)
if not defined ISCC (
  for /f "delims=" %%P in ('where /r "%USERPROFILE%\Desktop" ISCC.exe 2^>nul') do if not defined ISCC set "ISCC=%%P"
)
exit /b 0
