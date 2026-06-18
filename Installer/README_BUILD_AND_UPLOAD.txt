Logical Group Receipt Processor v5.8.42 - Easy Installer Folder

Fix:
- Check for Updates no longer navigates to /check-updates.
- It calls a background API endpoint and returns to the home page with a popup.
- The tab-close auto shutdown is disabled because it was causing empty-response errors on Windows.
- Keeps popup-only update notices and platform-specific installer behavior.

Build:
1. Open Installer.
2. Run BUILD_WINDOWS_EXE_INSTALLER.bat on Windows or BUILD_MAC_DMG.command on Mac.
3. Upload the contents of Installer/To Upload To Update Server after building.
