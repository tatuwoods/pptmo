#!/usr/bin/env bash
# pptmo (PPT Light) one-shot setup.
# Usage: setup.sh <target-dir> [--api-key KEY --api-base URL --model NAME]
# Copies app source, creates a venv, installs dependencies, optionally writes backend/.env.
set -euo pipefail

TARGET=""
API_KEY=""
API_BASE=""
MODEL=""

while [[ $# -gt 0 ]]; do
  case "$1" in
    --api-key) API_KEY="$2"; shift 2 ;;
    --api-base) API_BASE="$2"; shift 2 ;;
    --model) MODEL="$2"; shift 2 ;;
    *) TARGET="$1"; shift ;;
  esac
done

if [[ -z "$TARGET" ]]; then
  echo "usage: setup.sh <target-dir> [--api-key KEY --api-base URL --model NAME]" >&2
  exit 1
fi

SKILL_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
SRC="$SKILL_DIR/app"

if [[ ! -d "$SRC/backend" ]]; then
  echo "app source not found at $SRC (skill package incomplete?)" >&2
  exit 1
fi

command -v python3 >/dev/null || { echo "python3 not found" >&2; exit 1; }

if ! command -v soffice >/dev/null && ! command -v libreoffice >/dev/null; then
  echo "WARNING: soffice/libreoffice not on PATH — preview rendering will fail." >&2
  echo "         macOS: brew install --cask libreoffice ; Debian/Ubuntu: apt install libreoffice-impress" >&2
fi

mkdir -p "$TARGET"
# 只复制源码。正在使用的检出里 backend/ 下会有 data/（用户文稿）、.venv/、.env 和缓存，
# 这些属于那台机器上的运行态，不能带到新部署里。
if command -v rsync >/dev/null 2>&1; then
  rsync -a --exclude 'data/' --exclude '.venv/' --exclude '__pycache__/' \
    --exclude '.env' --exclude '*.pyc' --exclude '.pytest_cache/' "$SRC/" "$TARGET/"
else
  (cd "$SRC" && tar -cf - \
      --exclude './backend/data' --exclude './backend/.venv' --exclude './backend/.env' \
      --exclude '__pycache__' --exclude '*.pyc' --exclude '.pytest_cache' .) | (cd "$TARGET" && tar -xf -)
fi
[[ -f "$TARGET/backend/main.py" ]] || { echo "copy failed: $TARGET/backend/main.py missing" >&2; exit 1; }
cd "$TARGET/backend"

python3 -m venv .venv
.venv/bin/pip install --quiet --upgrade pip
.venv/bin/pip install --quiet -r requirements.txt

if [[ -n "$API_KEY" ]]; then
  umask 177
  {
    echo "DEEPSEEK_API_KEY=$API_KEY"
    [[ -n "$API_BASE" ]] && echo "DEEPSEEK_API_BASE=$API_BASE"
    [[ -n "$MODEL" ]] && echo "DEEPSEEK_MODEL=$MODEL"
    echo "RENDER_SCALE=2"
  } > .env
  echo "wrote backend/.env (600)"
else
  echo "no --api-key given: chat AI disabled; copy backend/.env.example to backend/.env to enable"
fi

# Optional launchd service templates (login items). The render worker is its own job on purpose:
# soffice spawned from a uvicorn that runs under launchd loses CJK glyphs, while a bash worker launched
# directly by launchd renders correctly. Without the worker the app still renders (in-process fallback
# after PPTMO_RENDER_WORKER_WAIT_S seconds), just without that guarantee.
mkdir -p "$TARGET/launchd"
for tmpl in "$SKILL_DIR"/scripts/launchd/*.plist.tmpl; do
  name="$(basename "$tmpl" .plist.tmpl)"
  sed "s#__TARGET__#$TARGET#g" "$tmpl" > "$TARGET/launchd/$name.plist"
done

echo
echo "setup complete."
echo "  start (foreground):"
echo "    cd $TARGET/backend && .venv/bin/python -m uvicorn main:app --host 127.0.0.1 --port 8090"
echo "    open http://127.0.0.1:8090"
echo "  or install as login services (recommended; includes the render worker):"
echo "    cp $TARGET/launchd/*.plist ~/Library/LaunchAgents/"
echo "    launchctl bootstrap gui/\$(id -u) ~/Library/LaunchAgents/pptlight-render-worker.plist"
echo "    launchctl bootstrap gui/\$(id -u) ~/Library/LaunchAgents/pptlight.plist"
