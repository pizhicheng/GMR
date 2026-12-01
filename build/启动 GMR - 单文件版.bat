@echo off
cd /d "%~dp0"

REM One-file exe unpacks itself to %TEMP% on every start; some security tools block that.
REM Pointing TEMP to a local .tmp folder usually avoids it.
if not exist ".tmp" mkdir ".tmp"
set "TEMP=%~dp0.tmp"
set "TMP=%~dp0.tmp"

echo Starting GMR ... (close this window to quit)
echo.
GMR.exe
set RC=%ERRORLEVEL%
if not "%RC%"=="0" (
  echo.
  echo GMR exited with code %RC%
  echo If it still does not open, use the portable folder version instead.
  pause
)
