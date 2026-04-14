#!/bin/zsh
cd "$(dirname "$0")"

APP_SUPPORT_DIR="$HOME/Library/Application Support/好友生日提醒"
DATA_DIR="$APP_SUPPORT_DIR/data"
OUTPUT_DIR="$APP_SUPPORT_DIR/output"
mkdir -p "$DATA_DIR" "$OUTPUT_DIR"

PYTHON_BIN=""
for candidate in /opt/anaconda3/bin/python3 "$(command -v python3)"; do
  if [ -x "$candidate" ]; then
    if "$candidate" - <<'PY' >/dev/null 2>&1
import importlib.util
raise SystemExit(0 if importlib.util.find_spec("flask") and importlib.util.find_spec("openpyxl") else 1)
PY
    then
      PYTHON_BIN="$candidate"
      break
    fi
  fi
done

if [ -z "$PYTHON_BIN" ]; then
  echo "没有找到带 Flask 和 openpyxl 的 Python，请先安装依赖。" >&2
  exit 1
fi

if [ ! -f "$DATA_DIR/friends.json" ] && [ -f "./data/friends.json" ]; then
  cp "./data/friends.json" "$DATA_DIR/friends.json"
fi

export BIRTHDAY_APP_DATA_DIR="$DATA_DIR"
export BIRTHDAY_APP_OUTPUT_DIR="$OUTPUT_DIR"
export BIRTHDAY_APP_SCRIPTS_DIR="$(pwd)/scripts"

"$PYTHON_BIN" app.py
