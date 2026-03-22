#!/bin/bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"

if [ ! -d ".venv" ]; then
  echo "未找到 .venv，请先执行 README 里的环境安装步骤。"
  read -r -p "按回车退出..."
  exit 1
fi

exec .venv/bin/python main.py
