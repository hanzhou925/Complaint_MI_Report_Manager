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
title Complaint MI v1.1.1 - process check
if /i "%~1"=="--site" goto site
if not "%~1"=="" goto usage
echo [MI 1.1.1] Local Chrome check. No company website, login or upload.
"%MI_PYTHON%" -B -u "%MI_ENTRY%" --check chrome
goto done
:site
echo [MI 1.1.1] Open https://ai.global.hsbc/ and check for an empty chat. No upload or send.
"%MI_PYTHON%" -B -u "%MI_ENTRY%" --check-site chrome
:done
set "CHECK_RC=%ERRORLEVEL%"
if not "%CHECK_RC%"=="0" echo FAIL - Exit code %CHECK_RC%. See the last stage above.
pause
exit /b %CHECK_RC%
:usage
echo Usage: CHECK_MI_PROCESS_111.bat [--site]
pause
exit /b 2
:missing
echo FAIL - Put both new BAT files and the whole mi_process_v111 folder next to the original app.py and workflows folder.
pause
exit /b 2
