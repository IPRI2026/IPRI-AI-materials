@echo off
setlocal
cd /d "%~dp0"
set "PYTHONUTF8=1"
set "PYTHONDONTWRITEBYTECODE=1"

set "IPRI_PYTHON=%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
if exist "%IPRI_PYTHON%" goto start_app

set "IPRI_PYTHON=%~dp0.venv\Scripts\python.exe"
if exist "%IPRI_PYTHON%" goto start_app

set "IPRI_PYTHON=python"

:start_app
"%IPRI_PYTHON%" "%~dp0ipri_ai.py"
if errorlevel 1 pause
