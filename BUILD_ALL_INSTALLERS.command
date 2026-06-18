#!/bin/bash
set -e
cd "$(dirname "$0")"

echo ""
echo "============================================================"
echo "Logical Group Receipt Processor - Build All Installers"
echo "============================================================"
echo ""

if [ "$(uname -s)" = "Darwin" ]; then
  echo "Building Mac DMG..."
  bash "Installer/BUILD_MAC_DMG.command"
else
  echo "Skipping Mac DMG: this build must run on macOS."
fi

if command -v cmd.exe >/dev/null 2>&1; then
  echo "Building Windows EXE through cmd.exe..."
  cmd.exe /c "Installer\\BUILD_WINDOWS_EXE_INSTALLER.bat"
elif [ -f "Installer/Logical_Group_Receipt_Processor_Setup.exe" ]; then
  echo "Windows EXE already exists. Copying it to the upload folder..."
  mkdir -p "Installer/To Upload To Update Server"
  cp -f "Installer/Logical_Group_Receipt_Processor_Setup.exe" "Installer/To Upload To Update Server/Logical_Group_Receipt_Processor_Setup.exe"
else
  echo "Windows EXE not built here. Run BUILD_ALL_INSTALLERS.bat inside Windows to create it."
fi

mkdir -p "Installer/To Upload To Update Server"
cp -f "Installer/latest.json" "Installer/To Upload To Update Server/latest.json"

echo ""
echo "Done. Upload everything in:"
echo "$(pwd)/Installer/To Upload To Update Server"
echo ""
