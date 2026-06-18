@echo off
setlocal EnableExtensions
title Logical Group Receipt Processor - Install Windows Build Tools

echo.
echo ============================================================
echo Logical Group Receipt Processor - Windows Build Tools
echo ============================================================
echo.

set "PYTHON_X64_DIR=C:\LogicalGroup\Python312x64"
set "PYTHON_X64_EXE=%PYTHON_X64_DIR%\python.exe"

echo This installs the tools needed to build the Windows EXE and installer:
echo   1. Python 3.12 - used by PyInstaller to create the app EXE
echo   2. Inno Setup 6 - used to create the installer Setup.exe
echo   3. Tesseract OCR - bundled into the app for receipt OCR
echo.

where winget >nul 2>nul
if errorlevel 1 (
  echo ERROR: winget was not found on this Windows install.
  echo.
  echo Install these manually:
  echo   Python 3.12: https://www.python.org/downloads/windows/
  echo   Inno Setup 6: https://jrsoftware.org/isdl.php
  echo   Tesseract OCR: https://github.com/UB-Mannheim/tesseract/wiki
  echo.
  echo When installing Python, check: Add python.exe to PATH
  echo.
  pause
  exit /b 1
)

echo Installing Python 3.12...
if /I "%PROCESSOR_ARCHITECTURE%"=="ARM64" (
  echo Windows ARM64 detected. Installing Python 3.12 x64 for build compatibility.
  winget install -e --id Python.Python.3.12 --architecture x64 --force
  py -3.12-64 -c "import sysconfig; assert sysconfig.get_platform().lower() == 'win-amd64'" >nul 2>nul
  if errorlevel 1 (
    echo.
    echo Winget did not register Python x64. Installing official Python 3.12.10 x64 to:
    echo %PYTHON_X64_DIR%
    powershell -NoProfile -ExecutionPolicy Bypass -Command "$url='https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe'; $out=Join-Path $env:TEMP 'python-3.12.10-amd64.exe'; Invoke-WebRequest -Uri $url -OutFile $out; Start-Process -FilePath $out -ArgumentList '/quiet InstallAllUsers=0 TargetDir=\"C:\LogicalGroup\Python312x64\" Include_launcher=0 Include_pip=1 Include_test=0 Shortcuts=0' -Wait"
  )
) else (
  winget install -e --id Python.Python.3.12
)

echo.
echo Installing Inno Setup 6...
winget install -e --id JRSoftware.InnoSetup

echo.
echo Installing Tesseract OCR...
winget install -e --id UB-Mannheim.TesseractOCR

echo.
echo Checking installed tools...
echo.

set "PYTHON_FOUND="
if /I "%PROCESSOR_ARCHITECTURE%"=="ARM64" (
  if exist "%PYTHON_X64_EXE%" (
    "%PYTHON_X64_EXE%" -c "import sysconfig; assert sysconfig.get_platform().lower() == 'win-amd64'" >nul 2>nul
    if not errorlevel 1 set "PYTHON_FOUND=1"
  )
  py -3.12-64 -c "import sysconfig; assert sysconfig.get_platform().lower() == 'win-amd64'" >nul 2>nul
  if not errorlevel 1 set "PYTHON_FOUND=1"
  if not defined PYTHON_FOUND if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" (
    "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" -c "import sysconfig; assert sysconfig.get_platform().lower() == 'win-amd64'" >nul 2>nul
    if not errorlevel 1 set "PYTHON_FOUND=1"
  )
  if not defined PYTHON_FOUND if exist "%ProgramFiles%\Python312\python.exe" (
    "%ProgramFiles%\Python312\python.exe" -c "import sysconfig; assert sysconfig.get_platform().lower() == 'win-amd64'" >nul 2>nul
    if not errorlevel 1 set "PYTHON_FOUND=1"
  )
  if not defined PYTHON_FOUND if exist "%ProgramFiles(x86)%\Python312\python.exe" (
    "%ProgramFiles(x86)%\Python312\python.exe" -c "import sysconfig; assert sysconfig.get_platform().lower() == 'win-amd64'" >nul 2>nul
    if not errorlevel 1 set "PYTHON_FOUND=1"
  )
  if not defined PYTHON_FOUND (
    echo Python x64: NOT FOUND
    echo On Windows ARM64, install Python 3.12 x64:
    echo winget install -e --id Python.Python.3.12 --architecture x64 --force
    echo Or use this folder:
    echo %PYTHON_X64_DIR%
    echo Or manually install the Windows installer ^(64-bit^) from:
    echo https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe
  )
) else (
  py -3 -c "import sys; print(sys.executable)" >nul 2>nul
  if not errorlevel 1 set "PYTHON_FOUND=1"
)

if not defined PYTHON_FOUND (
  python -c "import sys; print(sys.executable)" >nul 2>nul
  if not errorlevel 1 set "PYTHON_FOUND=1"
)

if defined PYTHON_FOUND (
  echo Python: OK
) else (
  echo Python: NOT FOUND
  echo If Windows opens the Microsoft Store for python, disable:
  echo Settings ^> Apps ^> Advanced app settings ^> App execution aliases
  echo Turn off python.exe and python3.exe, then reopen Command Prompt.
)

set "INNO_FOUND="
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "INNO_FOUND=1"
if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "INNO_FOUND=1"
if exist "%ProgramFiles(x86)%\Inno Setup 6\Compil32.exe" set "INNO_FOUND=1"
if exist "%ProgramFiles%\Inno Setup 6\Compil32.exe" set "INNO_FOUND=1"
if exist "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" set "INNO_FOUND=1"
if exist "%LOCALAPPDATA%\Programs\Inno Setup 6\Compil32.exe" set "INNO_FOUND=1"

if defined INNO_FOUND (
  echo Inno Setup: OK
) else (
  echo Inno Setup: NOT FOUND by this checker
  echo The build script will do a deeper search when it runs.
)

if exist "C:\Program Files\Tesseract-OCR\tesseract.exe" (
  echo Tesseract: OK
) else (
  echo Tesseract: NOT FOUND
)

echo.
echo Done. Close this window, open a new Command Prompt, then run:
echo   BUILD_WINDOWS_EXE_INSTALLER.bat
echo.
pause
