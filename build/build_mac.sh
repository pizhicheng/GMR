#!/bin/bash
# macOS 构建：产出 release/GMR.app 与 release/GMR-mac-<arch>.zip
set -e
cd "$(dirname "$0")/.."
python3 -m pip install -q openpyxl pyinstaller
python3 -m PyInstaller gmr.spec --noconfirm --clean

ARCH=$(uname -m)
NAME="GMR-mac-${ARCH}"
rm -rf "release/${NAME}.app" "release/${NAME}" "release/${NAME}.zip" "release/GMR.app"
mkdir -p release
cp -R dist/GMR.app "release/${NAME}.app"
cp "build/使用说明.txt" "release/"
cd release && zip -qry "${NAME}.zip" "${NAME}.app" "使用说明.txt" && cd ..
echo "完成：release/${NAME}.zip（内含 ${NAME}.app，双击即用）"
