#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "$0")/.." && pwd)"
OUT_DIR="${1:-$ROOT_DIR/dist}"
APP_PATH="$OUT_DIR/PPT微信修复器.app"

mkdir -p "$OUT_DIR"
rm -rf "$APP_PATH"

osacompile -o "$APP_PATH" "$ROOT_DIR/scripts/droplet.applescript"
cp "$ROOT_DIR/pptx_wechat_fixer.py" "$APP_PATH/Contents/Resources/pptx_wechat_fixer.py"
chmod +x "$APP_PATH/Contents/Resources/pptx_wechat_fixer.py"

echo "✅ Built macOS drag-and-drop app: $APP_PATH"
echo "   Tip: Drag any .pptx file or folder onto PPT微信修复器.app to repair in 1 second."
