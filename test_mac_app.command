#!/bin/bash

APP_NAME="Logical Group Receipt Processor"
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
APP_PATH="$SCRIPT_DIR/dist/$APP_NAME.app"

if [ ! -d "$APP_PATH" ]; then
  echo "The app has not been built yet."
  echo "Run build_mac_app.command first."
  read -p "Press Enter to close..."
  exit 1
fi

echo "Launching built app:"
echo "$APP_PATH"
echo ""

open "$APP_PATH"

echo ""
echo "If the browser does not open, check System Settings > Privacy & Security."
read -p "Press Enter to close..."
