@echo off
setlocal EnableExtensions
rem Project Setup bootstrap - updated 08.06.26
set "ROOT_DIR=%~dp0"
for %%I in ("%ROOT_DIR%.") do set "ROOT_DIR=%%~fI"
cd /d "%ROOT_DIR%" || exit /b 1
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
set "BOOTSTRAP=%ROOT_DIR%\portable_setup.py"
if not exist "%BOOTSTRAP%" (
  echo [setup] portable_setup.py not found.
  exit /b 1
)
set "PY_CMD="
where py >nul 2>&1
if not errorlevel 1 set "PY_CMD=py -3"
if not defined PY_CMD (
  where python >nul 2>&1
  if not errorlevel 1 set "PY_CMD=python"
)
if not defined PY_CMD (
  echo [setup] Python 3 not found. Install Python 3.11+ and retry.
  exit /b 1
)
%PY_CMD% "%BOOTSTRAP%" %*
set "RC=%ERRORLEVEL%"
endlocal & exit /b %RC%
