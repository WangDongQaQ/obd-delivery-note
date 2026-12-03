#!/usr/bin/env bash
# 选一个带 openpyxl + Pillow 的 python 来跑脚本（macOS 系统 python3 通常没有 openpyxl）。
set -euo pipefail
HERE="$(cd -P "$(dirname "$0")" && pwd)"
SKILL="$(cd -P "$HERE/.." && pwd)"
DATA="$HOME/.local/share/obd-delivery-note"
PY="${OBD_PYTHON:-}"
if [ -z "$PY" ]; then
  for cand in \
    "$HERE/../../../.venv/bin/python" \
    "$DATA/.venv/bin/python" \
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
if [ "${OBD_DELIVERY_NOTE_NO_UPDATE:-0}" != "1" ]; then
  if UPDATED_SKILL="$("$PY" "$HERE/update.py" "$SKILL" "$DATA")" && [ "$UPDATED_SKILL" != "$SKILL" ] \
      && [ -f "$UPDATED_SKILL/scripts/run.sh" ]; then
    OBD_DELIVERY_NOTE_NO_UPDATE=1 OBD_PYTHON="$PY" exec bash "$UPDATED_SKILL/scripts/run.sh" "$@"
  fi
fi
exec "$PY" "$HERE/delivery_note.py" "$@"
