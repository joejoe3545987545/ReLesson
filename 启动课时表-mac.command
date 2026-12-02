#!/bin/bash
# macOS 源码运行入口：双击本文件即可启动 ReLesson 的本地服务并打开浏览器。
# 需要 Python 3；openpyxl 缺失时会尝试自动安装到当前用户。
set -u
cd "$(dirname "$0")" || exit 1

PY=""
for cand in python3 /usr/bin/python3 /opt/homebrew/bin/python3 /usr/local/bin/python3; do
  if command -v "$cand" >/dev/null 2>&1; then
    PY="$cand"
    break
  fi
done

if [ -z "$PY" ]; then
  echo "没有找到 python3。"
  echo "请先安装 Python 3：https://www.python.org/downloads/"
  echo "装好后再双击本文件。"
  read -r -p "按回车键退出…" _
  exit 1
fi

if ! "$PY" -c "import openpyxl" >/dev/null 2>&1; then
  echo "正在安装导出 Excel 需要的 openpyxl…"
  "$PY" -m pip install --user openpyxl || {
    echo "安装 openpyxl 失败：请手动执行  $PY -m pip install --user openpyxl"
    read -r -p "按回车键退出…" _
    exit 1
  }
fi

echo "正在启动 ReLesson（关闭本终端窗口即停止服务）…"
exec "$PY" lesson.py serve --open
