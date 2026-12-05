#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"

.venv/bin/pyinstaller --noconfirm --clean CrizacSheetSync.spec
echo "Build complete: dist/CrizacSheetSync"
