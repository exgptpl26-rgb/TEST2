@echo off
setlocal EnableExtensions

cd /d "%~dp0" || exit /b 1

echo [STC] Starting task_daily_vb_den from:
echo %CD%
echo.

call setup.bat run
set "RC=%ERRORLEVEL%"

if not "%RC%"=="0" (
  echo.
  echo [STC] Failed to start task_daily_vb_den. Exit code: %RC%
  echo Press any key to close...
  pause >nul
  exit /b %RC%
)

echo.
echo [STC] task_daily_vb_den started in production detached/headless mode.
echo [STC] This BAT opens a console briefly. Use RUN_PROJECT_DAILY_VB_DEN.vbs for no-focus hidden launch.
timeout /t 5 >nul
endlocal
