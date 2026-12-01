@echo off
REM 在 Windows 上运行：产出 release\GMR-windows.zip（内含单文件 GMR.exe）
chcp 65001 >nul
cd /d "%~dp0.."
py -m pip install -q openpyxl pyinstaller
py -m PyInstaller gmr.spec --noconfirm --clean
if not exist release mkdir release
if exist release\GMR-windows rmdir /s /q release\GMR-windows
mkdir release\GMR-windows
copy dist\GMR.exe release\GMR-windows\
copy "build\使用说明.txt" release\GMR-windows\
powershell -Command "Compress-Archive -Path 'release\GMR-windows\*' -DestinationPath 'release\GMR-windows.zip' -Force"
echo.
echo 完成: release\GMR-windows.zip
echo 解压后双击 GMR.exe 即可，数据自动保存到 我的文档\GMR
pause
