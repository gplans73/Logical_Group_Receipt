@echo off
setlocal EnableExtensions
cd /d "%~dp0"

echo.
echo ============================================================
echo Logical Group Receipt Processor - Build All Installers
echo ============================================================
echo.

call "Installer\BUILD_WINDOWS_EXE_INSTALLER.bat"
if errorlevel 1 exit /b %errorlevel%

if exist "Installer\Logical_Group_Receipt_Processor_Mac_Installer.dmg" (
  if not exist "Installer\To Upload To Update Server" mkdir "Installer\To Upload To Update Server"
  copy /Y "Installer\Logical_Group_Receipt_Processor_Mac_Installer.dmg" "Installer\To Upload To Update Server\Logical_Group_Receipt_Processor_Mac_Installer.dmg" >nul
) else (
  echo.
  echo Mac DMG not found. Run BUILD_ALL_INSTALLERS.command on macOS to create it.
)

if not exist "Installer\To Upload To Update Server" mkdir "Installer\To Upload To Update Server"
copy /Y "Installer\latest.json" "Installer\To Upload To Update Server\latest.json" >nul

echo.
echo Done. Upload everything in:
echo %CD%\Installer\To Upload To Update Server
echo.
pause
