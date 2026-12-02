#!/bin/bash
set -euo pipefail
cd "$(dirname "$0")/.."
SIGNING_IDENTITY="$(bash ./scripts/signing-identity.sh)"
if [ -z "${PYTHON_BIN:-}" ]; then
  PYTHON_BIN=python3
  if [ -x venv/bin/python ]; then PYTHON_BIN=venv/bin/python; fi
  if [ -x .venv/bin/python ]; then PYTHON_BIN=.venv/bin/python; fi
fi
"$PYTHON_BIN" -m PyInstaller server.py \
  --name "LAN Voice Input" --windowed --icon icon.icns \
  --add-data "index.html:." --add-data "icon.icns:." --add-data "icon.png:." \
  --add-data "frontend:frontend" \
  --codesign-identity "$SIGNING_IDENTITY" --clean --noconfirm
codesign --verify --deep --strict "dist/LAN Voice Input.app"
echo "已构建并使用固定开发身份签名：dist/LAN Voice Input.app"
