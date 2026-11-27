#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"

echo "正在准备打包环境 (PyInstaller)..."
uv run --with pyinstaller pyinstaller \
  --noconfirm \
  --clean \
  --windowed \
  --name "控台提词PPT工具" \
  --add-data "ui:ui" \
  app.py

echo ""
echo "打包完成！独立 Mac 应用位于："
echo "  $(pwd)/dist/控台提词PPT工具.app"
echo "可直接压缩后发给其他 Mac 控台同事双击运行。"
