#!/bin/bash

APP_NAME="Logical Group Receipt Processor"
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
APP_PATH="$SCRIPT_DIR/dist/$APP_NAME.app"
DMG_PATH="$SCRIPT_DIR/$APP_NAME Installer.dmg"

echo "Removing macOS quarantine flags from built app and DMG if they exist..."

if [ -d "$APP_PATH" ]; then
  xattr -dr com.apple.quarantine "$APP_PATH" || true
  echo "Cleared quarantine on app."
fi

if [ -f "$DMG_PATH" ]; then
  xattr -d com.apple.quarantine "$DMG_PATH" || true
  echo "Cleared quarantine on DMG."
fi

echo "Done."
read -p "Press Enter to close..."
