#!/usr/bin/env bash
# Double-click launcher for Linux: prepares .venv once, then opens the workbench.
cd "$(dirname "$0")" || exit 1
if command -v python3 >/dev/null 2>&1; then
  exec python3 launch.py "$@"
fi
echo
echo "没有找到 python3，请先安装 Python 3.9 或更高版本：https://www.python.org/downloads/"
echo "安装完成后重新双击 start.command。"
read -r _
