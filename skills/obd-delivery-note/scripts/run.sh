#!/usr/bin/env bash
# 选一个带 openpyxl + Pillow 的 python 来跑脚本（macOS 系统 python3 通常没有 openpyxl）。
set -euo pipefail
HERE="$(cd -P "$(dirname "$0")" && pwd)"
PY="${OBD_PYTHON:-}"
if [ -z "$PY" ]; then
  for cand in \
    "$HERE/../../../.venv/bin/python" \
    "$HOME/.dsh/dsh-runtimes/dsh-primary-runtime/dependencies/python/bin/python3" \
    "/opt/homebrew/bin/python3" \
    "python3"; do
    if command -v "$cand" >/dev/null 2>&1 && "$cand" -c 'import openpyxl, PIL' >/dev/null 2>&1; then
      PY="$cand"
      break
    fi
  done
fi
if [ -z "$PY" ]; then
  echo "找不到带 openpyxl 和 Pillow 的 python3；用 OBD_PYTHON=/path/to/python3 指定。" >&2
  exit 1
fi
exec "$PY" "$HERE/delivery_note.py" "$@"
