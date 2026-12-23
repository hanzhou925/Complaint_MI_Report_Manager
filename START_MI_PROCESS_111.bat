@echo off
setlocal
cd /d "%~dp0"
set "PYTHONUTF8=1"
set "PYTHONDONTWRITEBYTECODE=1"
if not defined MI_PYTHON if exist "%~dp0.venv\Scripts\python.exe" set "MI_PYTHON=%~dp0.venv\Scripts\python.exe"
if not defined MI_PYTHON if exist "%~dp0venv\Scripts\python.exe" set "MI_PYTHON=%~dp0venv\Scripts\python.exe"
if not defined MI_PYTHON set "MI_PYTHON=python"
set "MI_ENTRY=%~dp0mi_process_v111\start.py"
if not exist "%MI_ENTRY%" goto missing
if not exist "%~dp0app.py" goto missing
if not exist "%~dp0workflows\" goto missing
title Complaint MI v1.1.1 - dedicated browser process
echo [MI 1.1.1] Keep this window running. Use only one Manager at a time.
"%MI_PYTHON%" -B -u "%MI_ENTRY%"
set "START_RC=%ERRORLEVEL%"
if not "%START_RC%"=="0" pause
exit /b %START_RC%
:missing
echo FAIL - Put both new BAT files and the whole mi_process_v111 folder next to the original app.py and workflows folder.
pause
exit /b 2
