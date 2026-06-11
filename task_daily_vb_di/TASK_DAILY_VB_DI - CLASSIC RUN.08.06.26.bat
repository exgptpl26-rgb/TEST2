@echo off
setlocal
rem Classic direct runner - updated 08.06.26
set "ROOT=%~dp0"
if not defined STC_LOCAL_RUNTIME_ROOT set "STC_LOCAL_RUNTIME_ROOT=%LOCALAPPDATA%\STC_AI_RUNTIME\task_daily_vb_di"
set "LOCAL_VENV=%STC_LOCAL_RUNTIME_ROOT%\.venv\Scripts"
cd /d "%ROOT%" || exit /b 1
if not defined DELETE_OLD_EXCEL (
  set "DELETE_OLD_EXCEL="
  set /p DELETE_OLD_EXCEL=Delete old Excel files before run? ^(y/N, Enter=N^): 
)
if "%DELETE_OLD_EXCEL%"=="" set "DELETE_OLD_EXCEL=N"
if /I "%DELETE_OLD_EXCEL%"=="Y" (
  echo [classic-run] Deleting old Excel files under processed\VBDI_* ...
  for /d %%D in ("%ROOT%processed\VBDI_*") do (
    if exist "%%~fD\*.xlsx" del /q "%%~fD\*.xlsx" >nul 2>&1
  )
) else (
  echo [classic-run] Keeping existing Excel files.
)
if not defined N_DAYS (
  set "N_DAYS="
  set /p N_DAYS=Phase C scope days ^(Enter=15, 0=all^): 
)
if "%N_DAYS%"=="" set "N_DAYS=15"
echo [classic-run] Preparing environment...
call "%ROOT%TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat" prepare
set "RC=%ERRORLEVEL%"
if not "%RC%"=="0" (
  echo [classic-run] Prepare failed with code %RC%.
  endlocal & exit /b %RC%
)
echo [classic-run] Running task_daily_vb_di (phase C days=%N_DAYS%)...
call "%LOCAL_VENV%\python.exe" "%ROOT%daily_task_vb_di.py" --date-scope-days %N_DAYS%
set "RC=%ERRORLEVEL%"
if not "%RC%"=="0" (
  echo [classic-run] Project exited with code %RC%.
)
endlocal & exit /b %RC%
