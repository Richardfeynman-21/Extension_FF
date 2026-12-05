#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"

if [ ! -d ".venv-mac" ]; then
    python3 -m venv .venv-mac
fi
source .venv-mac/bin/activate
python -m pip install --upgrade pip
pip install -r requirements.txt
pyinstaller --noconfirm --clean CrizacSheetSync.spec

echo "Build complete: dist/CrizacSheetSync.app"
