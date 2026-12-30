#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
APP_NAME="${APP_NAME:-excel-tool-portable}"
PLATFORM_TAG="${PLATFORM_TAG:-$(uname -s | tr '[:upper:]' '[:lower:]')-$(uname -m)}"
DIST_DIR="${DIST_DIR:-$ROOT_DIR/dist}"
TARGET_DIR="$DIST_DIR/${APP_NAME}-${PLATFORM_TAG}"
RUNTIME_SOURCE="${PYTHON_RUNTIME_DIR:-}"

if [ -z "$RUNTIME_SOURCE" ]; then
    echo "PYTHON_RUNTIME_DIR is required for a real portable release."
    echo "Example:"
    echo "  PYTHON_RUNTIME_DIR=/path/to/standalone/python PLATFORM_TAG=uos-x64 scripts/build_portable.sh"
    exit 1
fi

if [ ! -d "$RUNTIME_SOURCE" ]; then
    echo "Python runtime directory does not exist: $RUNTIME_SOURCE"
    exit 1
fi

rm -rf "$TARGET_DIR"
mkdir -p "$TARGET_DIR/app" "$TARGET_DIR/runtime" "$TARGET_DIR/data/uploads" "$TARGET_DIR/data/output" "$TARGET_DIR/data/configs/split" "$TARGET_DIR/data/configs/merge" "$TARGET_DIR/data/license"

echo "Copying application files..."
cp "$ROOT_DIR/app.py" "$TARGET_DIR/app/"
cp "$ROOT_DIR/core.py" "$TARGET_DIR/app/"
cp "$ROOT_DIR/requirements.txt" "$TARGET_DIR/app/"
cp "$ROOT_DIR/README.md" "$TARGET_DIR/app/"
cp -R "$ROOT_DIR/routes" "$TARGET_DIR/app/"
cp -R "$ROOT_DIR/services" "$TARGET_DIR/app/"
cp -R "$ROOT_DIR/excel_utils" "$TARGET_DIR/app/"
cp -R "$ROOT_DIR/templates" "$TARGET_DIR/app/"
cp -R "$ROOT_DIR/static" "$TARGET_DIR/app/"
cp "$ROOT_DIR/license/public_key.pem" "$TARGET_DIR/data/license/public_key.pem"

find "$TARGET_DIR/app" -type d -name "__pycache__" -prune -exec rm -rf {} +
find "$TARGET_DIR/app" -type f -name "*.pyc" -delete

echo "Copying Python runtime..."
cp -R "$RUNTIME_SOURCE" "$TARGET_DIR/runtime/python"

PYTHON_BIN="$TARGET_DIR/runtime/python/bin/python3"
if [ ! -x "$PYTHON_BIN" ]; then
    PYTHON_BIN="$TARGET_DIR/runtime/python/bin/python"
fi

if [ ! -x "$PYTHON_BIN" ]; then
    echo "Cannot find Python executable in copied runtime."
    echo "Expected runtime/python/bin/python3 or runtime/python/bin/python"
    exit 1
fi

echo "Installing dependencies into portable runtime..."
"$PYTHON_BIN" -m ensurepip --upgrade >/dev/null 2>&1 || true
"$PYTHON_BIN" -m pip install --upgrade pip
"$PYTHON_BIN" -m pip install -r "$TARGET_DIR/app/requirements.txt"

cp "$ROOT_DIR/packaging/portable/start.sh.template" "$TARGET_DIR/start.sh"
cp "$ROOT_DIR/packaging/portable/start.sh.template" "$TARGET_DIR/start.command"
cp "$ROOT_DIR/packaging/portable/start.bat.template" "$TARGET_DIR/start.bat"
cp "$ROOT_DIR/packaging/portable/README_PORTABLE.md" "$TARGET_DIR/README_PORTABLE.md"
chmod +x "$TARGET_DIR/start.sh" "$TARGET_DIR/start.command"

echo "Portable package prepared:"
echo "  $TARGET_DIR"
echo
echo "Optional zip command:"
echo "  cd \"$DIST_DIR\" && zip -r \"${APP_NAME}-${PLATFORM_TAG}.zip\" \"${APP_NAME}-${PLATFORM_TAG}\""
