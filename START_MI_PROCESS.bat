@echo off
setlocal
cd /d "%~dp0"
set "PYTHONUTF8=1"
set "PYTHONDONTWRITEBYTECODE=1"
if not defined MI_PYTHON if exist "%~dp0.venv\Scripts\python.exe" set "MI_PYTHON=%~dp0.venv\Scripts\python.exe"
if not defined MI_PYTHON if exist "%~dp0venv\Scripts\python.exe" set "MI_PYTHON=%~dp0venv\Scripts\python.exe"
if not defined MI_PYTHON set "MI_PYTHON=python"
title Complaint MI v1.1 - dedicated browser process
echo Starting Complaint MI v1.1 - dedicated browser process mode
echo Keep this window running. Use only one Manager at a time.
"%MI_PYTHON%" -B -u "%~dp0mi_process_v11\start.py"
if errorlevel 1 pause
endlocal
