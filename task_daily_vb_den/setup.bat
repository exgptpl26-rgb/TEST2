@echo off
setlocal EnableExtensions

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
if defined STC_PYTHON (
  if exist "%STC_PYTHON%" set "PY_CMD="%STC_PYTHON%""
)

where py >nul 2>&1
if not errorlevel 1 set "PY_CMD=py -3"

if not defined PY_CMD (
  where python >nul 2>&1
  if not errorlevel 1 set "PY_CMD=python"
)

if not defined PY_CMD (
  for %%P in (
    "%LOCALAPPDATA%\Programs\Python\Python314\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
    "%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
    "%ProgramFiles%\Python314\python.exe"
    "%ProgramFiles%\Python313\python.exe"
    "%ProgramFiles%\Python312\python.exe"
    "%ProgramFiles%\Python311\python.exe"
    "%ProgramFiles(x86)%\Python314\python.exe"
    "%ProgramFiles(x86)%\Python313\python.exe"
    "%ProgramFiles(x86)%\Python312\python.exe"
    "%ProgramFiles(x86)%\Python311\python.exe"
  ) do (
    if not defined PY_CMD if exist "%%~fP" set "PY_CMD="%%~fP""
  )
)

if not defined PY_CMD (
  for /d %%D in ("%APPDATA%\uv\python\*") do (
    if not defined PY_CMD if exist "%%~fD\python.exe" set "PY_CMD="%%~fD\python.exe""
  )
)

if not defined PY_CMD (
  echo [setup] Python 3 not found.
  echo [setup] Install Python 3.11+ or set STC_PYTHON to your local python.exe, then retry.
  exit /b 1
)

echo [setup] Bootstrap interpreter: %PY_CMD%
%PY_CMD% "%BOOTSTRAP%" %*
set "RC=%ERRORLEVEL%"
endlocal & exit /b %RC%
