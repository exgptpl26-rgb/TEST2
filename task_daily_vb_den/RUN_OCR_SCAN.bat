@echo off
setlocal EnableExtensions EnableDelayedExpansion

set "ROOT_DIR=%~dp0"
for %%I in ("%ROOT_DIR%.") do set "ROOT_DIR=%%~fI"
cd /d "%ROOT_DIR%" || exit /b 1

set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"

if not defined OCR_PROFILE set "OCR_PROFILE=ocr"
if not defined OCR_OUTPUT set "OCR_OUTPUT=%ROOT_DIR%\ocr_output"

set "VENV_PY=%ROOT_DIR%\.venv\Scripts\python.exe"
set "SETUP_BAT=%ROOT_DIR%\setup.bat"
set "SCAN_SCRIPT=%ROOT_DIR%\ocr_pdf_scan.py"

echo.
echo ============================================================
echo STC VB Den OCR scanner
echo Profile: %OCR_PROFILE%
echo Output : %OCR_OUTPUT%
echo ============================================================
echo.

if not exist "%SCAN_SCRIPT%" (
    echo [ocr_scan] ERROR: ocr_pdf_scan.py not found.
    goto :fail
)

echo [ocr_scan] Preparing environment...
call "%SETUP_BAT%" prepare --profile %OCR_PROFILE%
if errorlevel 1 (
    echo [ocr_scan] ERROR: setup failed.
    echo [ocr_scan] Try: setup.bat prepare --profile %OCR_PROFILE% --recreate-venv
    goto :fail
)

if not exist "%VENV_PY%" (
    echo [ocr_scan] ERROR: venv python not found at %VENV_PY%
    goto :fail
)

set "HAS_INPUT=0"
set "PREV_TOKEN="
for %%A in (%*) do (
    if /I "!PREV_TOKEN!"=="--input" set "HAS_INPUT=1"
    if /I "!PREV_TOKEN!"=="-i" set "HAS_INPUT=1"
    set "PREV_TOKEN=%%~A"
)

set "AUTO_INPUT="
if "%HAS_INPUT%"=="0" (
    set "DEFAULT_INPUT="
    for /f "usebackq delims=" %%L in (`"%VENV_PY%" -c "import json,pathlib; c=json.loads(pathlib.Path('config.json').read_text(encoding='utf-8')); print(c.get('output_root',''))" 2^>nul`) do (
        set "DEFAULT_INPUT=%%L"
    )
    if defined DEFAULT_INPUT if exist "!DEFAULT_INPUT!" (
        echo [ocr_scan] Auto input from config: !DEFAULT_INPUT!
        set "AUTO_INPUT=--input ""!DEFAULT_INPUT!"""
    ) else (
        echo [ocr_scan] ERROR: no --input provided and output_root not found in config.json
        echo [ocr_scan] Usage: RUN_OCR_SCAN.bat --input C:\path\to\pdf\folder
        goto :fail
    )
)

echo.
echo [ocr_scan] Running scan...
"%VENV_PY%" "%SCAN_SCRIPT%" --output "%OCR_OUTPUT%" %AUTO_INPUT% %*
set "RC=%ERRORLEVEL%"

echo.
if "%RC%"=="0" (
    echo [ocr_scan] Scan complete.
) else if "%RC%"=="130" (
    echo [ocr_scan] Scan interrupted. Re-run with --resume.
) else (
    echo [ocr_scan] Scan finished with exit code %RC%.
)
echo [ocr_scan] Output: %OCR_OUTPUT%
echo.

if /I "%STC_NO_PAUSE%"=="1" goto :exit
pause
goto :exit

:fail
if /I "%STC_NO_PAUSE%"=="1" goto :exit_fail
pause
:exit_fail
endlocal & exit /b 1

:exit
endlocal & exit /b %RC%
