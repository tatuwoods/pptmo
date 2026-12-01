#!/bin/bash
# pptmo 渲染 worker：建议由 launchd 常驻（用户 Aqua 会话直接子进程），
# 轮询队列目录，逐个执行 LibreOffice 转换。
# 为什么存在：uvicorn(launchd) 直接 spawn 的 soffice 在 launchd 会话链里
# 会丢失全部 CJK 字形；launchd 直接派生的 bash 进程渲染正常。
# 没有这个 worker 时后端会回退为进程内直接转换（v0.7 起），只是 launchd 部署下可能丢中文字形。
#
# 队列目录缺省 = <backend>/data/render-queue（与后端 render._queue_dir 同一条规则），
# 可用 PPTMO_RENDER_QUEUE 覆盖；LibreOffice 可用 PPTMO_SOFFICE 指定，
# 否则依次找 PATH 上的 soffice、macOS 应用包内路径。

HERE="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
QUEUE="${PPTMO_RENDER_QUEUE:-$(cd "$HERE/.." && pwd)/data/render-queue}"
SOFFICE="${PPTMO_SOFFICE:-$(command -v soffice 2>/dev/null || echo /Applications/LibreOffice.app/Contents/MacOS/soffice)}"
export PATH="${PATH:-/usr/local/bin:/usr/bin:/bin}:/opt/homebrew/bin"
: "${HOME:=$(cd ~ 2>/dev/null && pwd)}"; export HOME

# 不在这里退出：launchd KeepAlive 下退出会变成崩溃循环。缺 LibreOffice 时任务会快速失败，
# 后端拿到 "fail rc=127" 直接报错，比挂到超时清楚。
[[ -x "$SOFFICE" ]] || echo "render-worker: LibreOffice not found at $SOFFICE (set PPTMO_SOFFICE)" >&2

mkdir -p "$QUEUE"

while true; do
  for task_file in "$QUEUE"/*.task; do
    [ -e "$task_file" ] || continue   # glob 未命中时跳过
    IFS=$'\t' read -r pptx outdir scale < "$task_file"
    [ -z "$pptx" ] && { rm -f "$task_file"; continue; }
    # 认领标记：后端看到 .worker-profile / .worker-log 就知道任务已被接走，不会再回退为直接转换
    prof="$outdir/.worker-profile"
    mkdir -p "$outdir" "$prof"
    "$SOFFICE" \
      "-env:UserInstallation=file://$prof" \
      --headless --norestore --nologo --nodefault \
      --convert-to pdf --outdir "$outdir" "$pptx" > "$outdir/.worker-log" 2>&1
    rc=$?
    if [ $rc -eq 0 ] && ls "$outdir"/*.pdf >/dev/null 2>&1; then
      echo "ok" > "$task_file.done"
      rm -f "$task_file"
    else
      echo "fail rc=$rc" > "$task_file.done"
      mv "$task_file" "$task_file.failed"
    fi
  done
  sleep 1
done
