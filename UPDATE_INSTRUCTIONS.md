# Logical Group Receipt Processor v5.5 Update

## What changed

- Review table now has a Renamed File column.
- Web app header and footer now show the Logical Group logo.
- DMG/app build now uses the Logical Group app icon.
- OCR has been improved for image/PDF scans.
- Total recognition has a better fallback for obvious totals.
- GST/PST remain strict and are only added when tax labels are explicitly present.

## Run

```bash
chmod +x *.command
./Logical\ Group\ Receipt\ Processor.command
```

## Build the DMG

```bash
./build_mac_app.command
```

The DMG will be created in this folder:

```text
Logical Group Receipt Processor Installer.dmg
```

## Better OCR

For image-only/scanned receipts, install Tesseract:

```bash
brew install tesseract
```

Then scan again.
