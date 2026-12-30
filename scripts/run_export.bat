@echo off
chcp 65001 >nul
setlocal
set "PYTHONIOENCODING=utf-8"

set "SCRIPT_PATH=%~dp0..\src\export_master_data.py"
set "VENV_PY=%LOCALAPPDATA%\RfidInventoryEnv\Scripts\python.exe"

if defined PYTHON_PATH (
    "%PYTHON_PATH%" "%SCRIPT_PATH%"
) else if exist "%VENV_PY%" (
    "%VENV_PY%" "%SCRIPT_PATH%"
) else (
    python "%SCRIPT_PATH%"
)

exit /b %errorlevel%
