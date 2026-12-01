@echo off
REM 在 Windows 上运行本脚本：生成 release\GMR-windows.zip
chcp 65001 >nul
cd /d "%~dp0.."
py -m pip install -q openpyxl pyinstaller
py -m PyInstaller gmr.spec --noconfirm --clean
if not exist release mkdir release
if exist release\GMR-windows rmdir /s /q release\GMR-windows
mkdir release\GMR-windows\data
xcopy dist\GMR release\GMR-windows\ /E /I /Q
copy "build\启动 GMR.bat" "release\GMR-windows\"
copy "build\使用说明.txt" "release\GMR-windows\"
powershell -Command "Compress-Archive -Path 'release\GMR-windows\*' -DestinationPath 'release\GMR-windows.zip' -Force"
echo.
echo 完成: release\GMR-windows.zip
pause
