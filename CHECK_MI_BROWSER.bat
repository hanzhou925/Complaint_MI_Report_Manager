@echo off
setlocal
cd /d "%~dp0"
set "PYTHONUTF8=1"
set "PYTHONDONTWRITEBYTECODE=1"
if not defined MI_PYTHON if exist "%~dp0.venv\Scripts\python.exe" set "MI_PYTHON=%~dp0.venv\Scripts\python.exe"
if not defined MI_PYTHON if exist "%~dp0venv\Scripts\python.exe" set "MI_PYTHON=%~dp0venv\Scripts\python.exe"
if not defined MI_PYTHON set "MI_PYTHON=python"
echo Local MI browser check - no website, login or upload.
echo 1. Chrome only
echo 2. Microsoft Edge only
echo 3. Chrome and Edge
choice /c 123 /n /m "Choose an approved browser [1/2/3]: "
if errorlevel 4 exit /b 1
if errorlevel 3 (set "MI_TEST_CHANNEL=both") else if errorlevel 2 (set "MI_TEST_CHANNEL=msedge") else (set "MI_TEST_CHANNEL=chrome")
"%MI_PYTHON%" -B -u "%~dp0check_mi_browser.py" --channel %MI_TEST_CHANNEL%
set "MI_TEST_CODE=%ERRORLEVEL%"
pause
exit /b %MI_TEST_CODE%
