@echo off
cd /d "%~dp0"
echo Choose the data folder in the dialog, then GMR will start.
echo.
GMR.exe --choose-data-dir
set RC=%ERRORLEVEL%
if not "%RC%"=="0" (
  echo.
  echo GMR exited with code %RC%
  pause
)
