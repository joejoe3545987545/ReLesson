#!/usr/bin/env bash
# 验证打包后的 ReLesson.app 真能启动：后端就绪、内嵌页面加载、能截图。
# CI 的 mac 构建用它；本地 Mac 上打包后也能手动跑。
#
#   scripts/mac-launch-smoke.sh                     # 自动找 release/mac*/ReLesson.app
#   scripts/mac-launch-smoke.sh /Applications/ReLesson.app
#
# 先直接执行可执行文件（能带 RELESSON_SHOT 截图），失败再用 open 走 LaunchServices 重试，
# 最后统一打印崩溃报告 / 系统日志 / 签名信息，方便在 CI 里定位问题。
set -uo pipefail

APP="${1:-}"
if [ -z "$APP" ]; then
  APP=$(ls -d release/mac*/ReLesson.app 2>/dev/null | head -1)
fi
if [ -z "$APP" ] || [ ! -d "$APP" ]; then
  echo "找不到 ReLesson.app，请先打包（npx electron-builder --mac）" >&2
  exit 1
fi
echo "APP=$APP"

USER_DATA="$HOME/Library/Application Support/ReLesson"
LOG="$USER_DATA/logs/main.log"
WORK="${RUNNER_TEMP:-$PWD}"
SHOT="$WORK/app-shot.png"
STDOUT="$WORK/app-stdout.log"
rm -rf "$USER_DATA" "$SHOT" "$STDOUT"
mkdir -p "$WORK"

wait_for() { # $1=日志关键词 $2=最多等几秒 [pid]
  local pattern="$1" secs="$2" pid="${3:-}" i
  for ((i = 0; i < secs; i++)); do
    if [ -s "$LOG" ] && grep -q "$pattern" "$LOG" 2>/dev/null; then return 0; fi
    if [ -n "$pid" ] && ! kill -0 "$pid" 2>/dev/null; then return 1; fi
    sleep 1
  done
  return 1
}

dump_diagnostics() {
  echo "--- app stdout/stderr ---"
  cat "$STDOUT" 2>/dev/null || true
  echo "--- main.log ---"
  cat "$LOG" 2>/dev/null || true
  echo "--- 崩溃报告 ---"
  ls -t "$HOME/Library/Logs/DiagnosticReports" 2>/dev/null | head -10 || true
  for report in $(ls -t "$HOME"/Library/Logs/DiagnosticReports/ReLesson* 2>/dev/null | head -2); do
    echo "== $report"
    python3 - "$report" <<'PY' || head -c 4000 "$report"
import json, sys
raw = open(sys.argv[1], encoding="utf-8", errors="replace").read()
_, body = raw.split("\n", 1)
data = json.loads(body)
print("exception:", data.get("exception"))
print("termination:", data.get("termination"))
imgs = [img.get("name") or img.get("path") for img in data.get("usedImages", [])]
for thread in data.get("threads", []):
    if not thread.get("triggered"):
        continue
    print("thread:", thread.get("id"), thread.get("queue"))
    for frame in thread.get("frames", [])[:25]:
        index = frame.get("imageIndex")
        name = imgs[index] if isinstance(index, int) and 0 <= index < len(imgs) else "?"
        print("   ", name, frame.get("symbol", "?"), frame.get("symbolLocation", ""))
PY
    echo
  done
  echo "--- 系统日志（ReLesson） ---"
  log show --last 10m --style compact --predicate 'process == "ReLesson"' 2>/dev/null | tail -60 || true
  echo "--- 签名信息 ---"
  codesign -dvvv --entitlements :- "$APP" 2>&1 | head -40 || true
  spctl -a -vvv -t exec "$APP" 2>&1 || true
  sw_vers || true
  system_profiler SPDisplaysDataType 2>/dev/null | head -20 || true
}

direct_ok=1
open_ok=1

echo "== 方式 1：直接执行可执行文件（能截图）"
ELECTRON_ENABLE_LOGGING=1 RELESSON_SHOT="$SHOT" "$APP/Contents/MacOS/ReLesson" --enable-logging=stderr >"$STDOUT" 2>&1 &
pid=$!
if wait_for "内嵌页面导航" 90 "$pid"; then
  direct_ok=0
  for ((i = 0; i < 30; i++)); do [ -s "$SHOT" ] && break; sleep 1; done
fi
kill "$pid" 2>/dev/null || true
sleep 1
pkill -f "ReLesson.app/Contents/MacOS/ReLesson" 2>/dev/null || true

if [ "$direct_ok" -ne 0 ]; then
  cp "$LOG" "$WORK/main-direct-attempt.log" 2>/dev/null || true
  dump_diagnostics
  echo "== 方式 2：用 open 走 LaunchServices 启动（没有 RELESSON_SHOT，不截图）"
  rm -f "$LOG"
  open -n "$APP"
  if wait_for "内嵌页面导航" 90; then
    open_ok=0
  fi
  osascript -e 'tell application "ReLesson" to quit' >/dev/null 2>&1 || true
  sleep 2
  pkill -f "ReLesson.app/Contents/MacOS/ReLesson" 2>/dev/null || true
fi

echo "--- 最终 main.log ---"
cat "$LOG" 2>/dev/null || true
[ "$direct_ok" -ne 0 ] && [ "$open_ok" -ne 0 ] && dump_diagnostics

status=0
if ! grep -q "后端就绪" "$LOG" 2>/dev/null; then
  echo "::error::没有看到「后端就绪」" >&2
  status=1
fi
if ! grep -q "内嵌页面导航" "$LOG" 2>/dev/null; then
  echo "::error::没有看到「内嵌页面导航」" >&2
  status=1
fi
if ! grep -q "userData=.*ReLesson" "$LOG" 2>/dev/null; then
  echo "::error::userData 路径不对" >&2
  status=1
fi
if [ "$direct_ok" -eq 0 ] && [ ! -s "$SHOT" ]; then
  echo "::error::直接启动成功但没有截图" >&2
  status=1
fi
if [ "$direct_ok" -ne 0 ]; then
  echo "提示：直接执行会崩溃，但用 open 启动正常——请在安装说明里要求用户从 Finder/启动台打开。"
fi

exit "$status"
