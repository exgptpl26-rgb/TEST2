@echo off
setlocal EnableExtensions

cd /d "%~dp0" || exit /b 1

echo [STC] Starting WATCH mode from:
echo %CD%
echo.

call setup.bat run-watch
set "RC=%ERRORLEVEL%"

if not "%RC%"=="0" (
  echo.
  echo [STC] Failed to start watch mode. Exit code: %RC%
  echo Press any key to close...
  pause >nul
  exit /b %RC%
)

echo.
echo [STC] Watch mode started in detached passive-monitor mode.
echo [STC] Browser should auto-minimize; you can restore it manually when needed.
timeout /t 5 >nul
endlocal
