@echo off
setlocal EnableExtensions

set "LAUNCHER_DIR=%~dp0"
for %%I in ("%LAUNCHER_DIR%..") do set "ROOT_DIR=%%~fI"
cd /d "%ROOT_DIR%" || exit /b 1

if "%~1"=="" goto :menu

if /I "%~1"=="run" (
  call "%ROOT_DIR%\setup.bat" run
  set "RC=%ERRORLEVEL%"
  endlocal & exit /b %RC%
)

if /I "%~1"=="watch" (
  call "%ROOT_DIR%\setup.bat" run-watch
  set "RC=%ERRORLEVEL%"
  endlocal & exit /b %RC%
)

if /I "%~1"=="docs" (
  call "%ROOT_DIR%\setup.bat" docs
  set "RC=%ERRORLEVEL%"
  endlocal & exit /b %RC%
)

if /I "%~1"=="ocr-setup" (
  call "%ROOT_DIR%\setup.bat" ocr-setup
  set "RC=%ERRORLEVEL%"
  endlocal & exit /b %RC%
)

if /I "%~1"=="ocr-setup-advanced" (
  call "%ROOT_DIR%\setup.bat" ocr-setup-advanced
  set "RC=%ERRORLEVEL%"
  endlocal & exit /b %RC%
)

if /I "%~1"=="help" goto :help
if /I "%~1"=="/?" goto :help

call "%ROOT_DIR%\setup.bat" run
set "RC=%ERRORLEVEL%"
endlocal & exit /b %RC%

:menu
cls
color 1F
echo ============================================================
echo   STC VB DEN - CLASSIC RUN
echo   Fast Console Menu ^| Menu nhanh cho van hanh co ban
echo ============================================================
echo   Root ^| Thu muc: %ROOT_DIR%
echo.
echo   [1/R] Run now            ^| Chay quy trinh mac dinh ngay
echo   [2/W] Watch / debug      ^| Chay che do theo doi va debug
echo   [3/D] Open docs          ^| Mo tai lieu huong dan nhanh
echo   [4/O] OCR setup          ^| Cai dat OCR co ban
echo   [5/A] OCR setup adv.     ^| Cai dat OCR day du hon
echo   [X] Exit                 ^| Thoat menu
echo.
echo   Tip: double-click = menu, so hoac chu deu chay duoc.
echo ============================================================
choice /c 1R2W3D4O5AX /n /m "Select / Chon: "
set "OPT=%ERRORLEVEL%"

if "%OPT%"=="1" goto :run_now
if "%OPT%"=="2" goto :watch_now
if "%OPT%"=="3" goto :watch_now
if "%OPT%"=="4" goto :docs_now
if "%OPT%"=="5" goto :docs_now
if "%OPT%"=="6" goto :ocr_setup_now
if "%OPT%"=="7" goto :ocr_setup_now
if "%OPT%"=="8" goto :ocr_setup_advanced_now
if "%OPT%"=="9" goto :ocr_setup_advanced_now
if "%OPT%"=="10" goto :exit_ok
if "%OPT%"=="11" goto :exit_ok
goto :exit_ok

:run_now
call "%ROOT_DIR%\setup.bat" run
set "RC=%ERRORLEVEL%"
goto :done

:watch_now
call "%ROOT_DIR%\setup.bat" run-watch
set "RC=%ERRORLEVEL%"
goto :done

:docs_now
call "%ROOT_DIR%\setup.bat" docs
set "RC=%ERRORLEVEL%"
goto :done

:ocr_setup_now
call "%ROOT_DIR%\setup.bat" ocr-setup
set "RC=%ERRORLEVEL%"
goto :done

:ocr_setup_advanced_now
call "%ROOT_DIR%\setup.bat" ocr-setup-advanced
set "RC=%ERRORLEVEL%"
goto :done

:done
echo.
echo Returning to classic menu in 2s... ^| Quay lai menu sau 2 giay...
timeout /t 2 >nul
goto :menu

:exit_ok
endlocal & exit /b 0

:help
echo.
echo TASK DAILY VB DEN - CLASSIC RUN.08.06.26.bat
echo.
echo No arg             : open classic console menu
echo run                : setup.bat run
echo watch              : setup.bat run-watch
echo docs               : setup.bat docs
echo ocr-setup          : setup.bat ocr-setup
echo ocr-setup-advanced : setup.bat ocr-setup-advanced
echo Hotkeys            : 1/R 2/W 3/D 4/O 5/A X
echo.
endlocal & exit /b 0
