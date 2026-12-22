@echo off
setlocal
cd /d "%~dp0"
set "PYTHONUTF8=1"
set "PYTHONDONTWRITEBYTECODE=1"
if not defined MI_PYTHON if exist "%~dp0.venv\Scripts\python.exe" set "MI_PYTHON=%~dp0.venv\Scripts\python.exe"
if not defined MI_PYTHON if exist "%~dp0venv\Scripts\python.exe" set "MI_PYTHON=%~dp0venv\Scripts\python.exe"
if not defined MI_PYTHON set "MI_PYTHON=python"
title Complaint MI Report Manager - local service
echo Starting Complaint MI Report Manager...
echo You can minimize this window. Close it only after the report has stopped.
"%MI_PYTHON%" -B -u "%~dp0app.py"
if errorlevel 1 (
  echo.
  echo Check Python 3.11 or newer, or set MI_PYTHON to your Python executable.
  pause
)
endlocal
