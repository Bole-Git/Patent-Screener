#!/bin/bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"
export PYINSTALLER_CONFIG_DIR="$SCRIPT_DIR/.pyinstaller"

if [ ! -d ".venv" ]; then
  python3 -m venv .venv
fi

.venv/bin/pip install -r requirements.txt pyinstaller
.venv/bin/python -m playwright install chromium

.venv/bin/pyinstaller \
  --clean \
  --noconfirm \
  --windowed \
  --name "Patent Analyzer" \
  main.py

PLAYWRIGHT_CACHE_DIR="$HOME/Library/Caches/ms-playwright"
APP_BROWSER_DIR="$SCRIPT_DIR/dist/Patent Analyzer.app/Contents/Resources/playwright/driver/package/.local-browsers"

if [ -d "$PLAYWRIGHT_CACHE_DIR" ]; then
  mkdir -p "$APP_BROWSER_DIR"
  for item in "$PLAYWRIGHT_CACHE_DIR"/chromium-* "$PLAYWRIGHT_CACHE_DIR"/ffmpeg-*; do
    if [ -e "$item" ]; then
      cp -R "$item" "$APP_BROWSER_DIR/"
    fi
  done
  echo "已复制 Playwright 浏览器到 App: $APP_BROWSER_DIR"
else
  echo "未找到本机 Playwright 浏览器缓存，App 将在运行时尝试使用系统缓存路径。"
fi

echo "构建完成：$SCRIPT_DIR/dist/Patent Analyzer.app"
