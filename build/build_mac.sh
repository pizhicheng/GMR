#!/bin/bash
# macOS 构建：生成 release/GMR-mac-<arch>.zip
set -e
cd "$(dirname "$0")/.."
python3 -m pip install -q openpyxl pyinstaller
python3 -m PyInstaller gmr.spec --noconfirm --clean

ARCH=$(uname -m)
NAME="GMR-mac-${ARCH}"
rm -rf "release/${NAME}" "release/${NAME}.zip"
mkdir -p "release/${NAME}/data"
cp -R dist/GMR/. "release/${NAME}/"
cp "build/启动 GMR.command" "release/${NAME}/"
cp "build/使用说明.txt" "release/${NAME}/" 2>/dev/null || true
chmod +x "release/${NAME}/启动 GMR.command"
cd release && zip -qr "${NAME}.zip" "${NAME}" && cd ..
echo "完成：release/${NAME}.zip"
