@echo off
cd /d "%~dp0"
echo Starting GMR ... (close this window to quit)
echo.
GMR\GMR.exe
set RC=%ERRORLEVEL%
if not "%RC%"=="0" (
  echo.
  echo GMR exited with code %RC%
  echo See log: %USERPROFILE%\Documents\GMR\gmr-startup.log
  pause
)
