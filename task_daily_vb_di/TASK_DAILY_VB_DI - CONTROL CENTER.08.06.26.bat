@echo off
setlocal
rem Control Center launcher - fast open, updated 08.06.26
set "ROOT=%~dp0"
if not defined STC_LOCAL_RUNTIME_ROOT set "STC_LOCAL_RUNTIME_ROOT=%LOCALAPPDATA%\STC_AI_RUNTIME\task_daily_vb_di"
set "LOCAL_VENV=%STC_LOCAL_RUNTIME_ROOT%\.venv\Scripts"
cd /d "%ROOT%" || exit /b 1
echo [control-center] Opening GUI immediately...
if not exist "%LOCAL_VENV%\python.exe" (
  echo [control-center] Local runtime missing. Preparing local machine runtime first...
  call "%ROOT%TASK_DAILY_VB_DI - PROJECT SETUP.08.06.26.bat" prepare
)
if exist "%LOCAL_VENV%\pythonw.exe" (
  start "" "%LOCAL_VENV%\pythonw.exe" "%ROOT%vb_di_control_center.py"
) else (
  start "" "%LOCAL_VENV%\python.exe" "%ROOT%vb_di_control_center.py"
)
endlocal & exit /b 0
