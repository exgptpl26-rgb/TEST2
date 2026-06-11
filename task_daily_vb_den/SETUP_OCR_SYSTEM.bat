@echo off
setlocal EnableExtensions EnableDelayedExpansion

set "ROOT_DIR=%~dp0"
for %%I in ("%ROOT_DIR%.") do set "ROOT_DIR=%%~fI"
cd /d "%ROOT_DIR%" || exit /b 1

set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"

set "MODE_ADVANCED=0"
set "MODE_PADDLE_ONLY=0"
set "MODE_CHECK_ONLY=0"
set "NO_PAUSE=0"

for %%A in (%*) do (
    if /I "%%A"=="--advanced" set "MODE_ADVANCED=1"
    if /I "%%A"=="--paddle-only" set "MODE_PADDLE_ONLY=1"
    if /I "%%A"=="--check-only" set "MODE_CHECK_ONLY=1"
    if /I "%%A"=="--no-pause" set "NO_PAUSE=1"
)

echo.
echo ============================================================
if "%MODE_CHECK_ONLY%"=="1" (
    echo STC VB Den OCR setup - CHECK ONLY
) else if "%MODE_PADDLE_ONLY%"=="1" (
    echo STC VB Den OCR setup - PADDLE ONLY
) else if "%MODE_ADVANCED%"=="1" (
    echo STC VB Den OCR setup - ADVANCED
) else (
    echo STC VB Den OCR setup - CORE
)
echo ============================================================
echo.

net session >nul 2>&1
if %errorlevel% equ 0 (
    set "IS_ADMIN=1"
    echo [sys_setup] Running as Administrator.
) else (
    set "IS_ADMIN=0"
    echo [sys_setup] Running without Administrator rights.
)
echo.

set "PY_CMD="
where py >nul 2>&1
if not errorlevel 1 (
    py -3.11 -c "print('ok')" >nul 2>&1 && set "PY_CMD=py -3.11" && goto :py_found
    py -3.12 -c "print('ok')" >nul 2>&1 && set "PY_CMD=py -3.12" && goto :py_found
    py -3.13 -c "print('ok')" >nul 2>&1 && set "PY_CMD=py -3.13" && goto :py_found
    set "PY_CMD=py -3" && goto :py_found
)
where python >nul 2>&1
if not errorlevel 1 (
    set "PY_CMD=python"
    goto :py_found
)

echo [sys_setup] ERROR: Python 3 not found.
goto :fail

:py_found
echo [sys_setup] Python: %PY_CMD%
for /f "usebackq delims=" %%V in (`%PY_CMD% -c "import sys; print(sys.version)" 2^>nul`) do echo [sys_setup] Version: %%V
echo.

set "SYS_SCRIPT=%ROOT_DIR%\setup_ocr_system.py"
if not exist "%SYS_SCRIPT%" (
    echo [sys_setup] ERROR: setup_ocr_system.py not found.
    goto :fail
)

if "%MODE_CHECK_ONLY%"=="1" (
    %PY_CMD% "%SYS_SCRIPT%" --check-only
    if errorlevel 1 goto :fail
    goto :done
)

if not "%MODE_PADDLE_ONLY%"=="1" (
    echo [sys_setup] Step 1/3: setup.bat prepare --profile ocr
    call "%ROOT_DIR%\setup.bat" prepare --profile ocr
    if errorlevel 1 (
        echo [sys_setup] ERROR: OCR profile setup failed.
        echo [sys_setup] Try: setup.bat prepare --profile ocr --recreate-venv
        goto :fail
    )
    echo.
)

set "SYS_ARGS=--is-admin %IS_ADMIN%"
if "%MODE_ADVANCED%"=="1" set "SYS_ARGS=%SYS_ARGS% --advanced"
if "%MODE_PADDLE_ONLY%"=="1" set "SYS_ARGS=%SYS_ARGS% --paddle-only"

if "%MODE_PADDLE_ONLY%"=="1" (
    echo [sys_setup] Step 1/1: install PaddleOCR stack
) else if "%MODE_ADVANCED%"=="1" (
    echo [sys_setup] Step 2/3: install system OCR + PaddleOCR
) else (
    echo [sys_setup] Step 2/3: install system OCR tools
)

%PY_CMD% "%SYS_SCRIPT%" %SYS_ARGS%
set "SYS_RC=%ERRORLEVEL%"
if not "%SYS_RC%"=="0" (
    echo [sys_setup] WARNING: setup_ocr_system.py exited with code %SYS_RC%.
)
echo.

if not "%MODE_PADDLE_ONLY%"=="1" (
    echo [sys_setup] Step 3/3: final readiness check
    %PY_CMD% "%SYS_SCRIPT%" --check-only
)

:done
echo.
echo ============================================================
echo Setup complete.
echo Canonical command:
echo   SETUP_OCR_SYSTEM.bat
echo Advanced command:
echo   SETUP_OCR_SYSTEM.bat --advanced
echo Scan command:
echo   RUN_OCR_SCAN.bat --input ^<folder^>
echo ============================================================
if "%NO_PAUSE%"=="1" goto :exit_ok
if /I "%STC_NO_PAUSE%"=="1" goto :exit_ok
pause
:exit_ok
endlocal & exit /b 0

:fail
if "%NO_PAUSE%"=="1" goto :exit_fail
if /I "%STC_NO_PAUSE%"=="1" goto :exit_fail
pause
:exit_fail
endlocal & exit /b 1
