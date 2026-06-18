# Logical Group Receipt Processor - Mac DMG Build Guide

## Fast path

1. Double-click `install_mac.command`.
2. Install OCR support if you want better scanned receipt detection:

```bash
brew install tesseract
```

3. Double-click `build_mac_app.command`.

The build will create:

```text
Logical Group Receipt Processor Installer.dmg
```

Open the DMG and drag the app into Applications.

## Testing before using the DMG

After the build finishes, double-click:

```text
test_mac_app.command
```

## If macOS blocks the app

Right-click the app and choose **Open**.

For your own Mac, you can also run:

```bash
xattr -dr com.apple.quarantine "/Applications/Logical Group Receipt Processor.app"
```

## Notes

This is an unsigned personal build. It is fine for your own computer. To give it to other people professionally, the app should be code signed and notarized with an Apple Developer account.
