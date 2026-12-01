@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist data mkdir data
echo ==========================================
echo   GMR 供需管理工具
echo   数据目录: %cd%\data
echo   请把 5 个 Excel 放进 data 目录
echo   (GMR表 / FCST / 833订单表 / 未交货订单 / 物料盘算)
echo   浏览器会自动打开; 关闭此窗口即退出
echo ==========================================
echo.
GMR.exe
pause
