@echo off
setlocal EnableExtensions

set "LAUNCHER_DIR=%~dp0"
set "INTERNAL_DIR=%LAUNCHER_DIR%_internal\"
for %%I in ("%LAUNCHER_DIR%..") do set "ROOT_DIR=%%~fI"
cd /d "%ROOT_DIR%" || exit /b 1

set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"

set "PY_GUI=%INTERNAL_DIR%stc_control_center.py"
if exist "%PY_GUI%" (
  where py >nul 2>&1
  if not errorlevel 1 (
    start "" py -3 "%PY_GUI%"
    endlocal & exit /b 0
  )
  where python >nul 2>&1
  if not errorlevel 1 (
    start "" python "%PY_GUI%"
    endlocal & exit /b 0
  )
)

set "PS_GUI=%INTERNAL_DIR%STC_CONTROL_CENTER.ps1"
if exist "%PS_GUI%" (
  start "" powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%PS_GUI%"
  endlocal & exit /b 0
)

echo Control Center GUI not found. Falling back to setup.bat run.
call "%ROOT_DIR%\setup.bat" run
set "RC=%ERRORLEVEL%"
endlocal & exit /b %RC%
