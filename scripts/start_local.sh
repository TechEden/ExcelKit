#!/usr/bin/env bash
set -e

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
cd "$ROOT_DIR"

PYTHON_BIN="${PYTHON_BIN:-python3}"
VENV_DIR="${VENV_DIR:-$ROOT_DIR/.venv}"

if [ ! -d "$VENV_DIR" ]; then
    echo "Creating local Python virtual environment..."
    "$PYTHON_BIN" -m venv "$VENV_DIR"
fi

. "$VENV_DIR/bin/activate"

echo "Installing Python dependencies..."
python -m pip install --upgrade pip
python -m pip install -r requirements.txt

export APP_DATA_DIR="${APP_DATA_DIR:-$ROOT_DIR}"
export FLASK_HOST="${FLASK_HOST:-127.0.0.1}"
export FLASK_PORT="${FLASK_PORT:-5001}"
export FLASK_DEBUG="${FLASK_DEBUG:-0}"

echo "Starting Excel batch tool..."
echo "Open http://${FLASK_HOST}:${FLASK_PORT} in your browser."
python app.py
