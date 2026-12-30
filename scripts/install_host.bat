@echo off
chcp 65001 >nul
setlocal EnableDelayedExpansion
set "PYTHONIOENCODING=utf-8"

REM Sync interval in minutes (180 = 3 hours; change to 30 or 60 if needed)
set "INTERVAL_MINUTES=180"
set "VENV_DIR=%LOCALAPPDATA%\RfidInventoryEnv"
set "TASK_NAME=RFID_Export_Master_Data"

for %%I in ("%~dp0..") do set "REPO_DIR=%%~fI"

echo ============================================================
echo   HOST SETUP - SCHEDULED RFID MASTER DATA EXPORT
echo   Interval: every %INTERVAL_MINUTES% minutes
echo ============================================================
echo.

REM --- Step 1: Locate real Python 3 (ignoring Windows Store alias stubs) ---
echo [1/4] Checking Python installation...
set "BASE_PY="
for /f "usebackq delims=" %%I in (`py -3 -c "import sys; print(sys.executable)" 2^>nul`) do (
    if exist "%%~I" set "BASE_PY=%%~I"
)
if not defined BASE_PY (
    for /f "usebackq delims=" %%I in (`python -c "import sys; print(sys.executable)" 2^>nul`) do (
        if exist "%%~I" set "BASE_PY=%%~I"
    )
)

if not defined BASE_PY (
    echo     Python not found. Installing Python 3.12 (per-user, no Admin required^)...
    winget install -e --id Python.Python.3.12 --scope user --silent --accept-package-agreements --accept-source-agreements
    if errorlevel 1 (
        echo [ERROR] Failed to install Python via winget. Install Python 3.12 manually and rerun.
        pause
        exit /b 1
    )
    for %%P in (
        "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
        "C:\Program Files\Python312\python.exe"
    ) do (
        if exist "%%~P" set "BASE_PY=%%~P"
    )
)

if not defined BASE_PY (
    echo [ERROR] Unable to locate python.exe. Restart your terminal and rerun install_host.bat.
    pause
    exit /b 1
)
echo     OK: %BASE_PY%
echo.

REM --- Step 2: Create isolated venv & install requirements ---
echo [2/4] Setting up virtual environment and dependencies...
if not exist "%VENV_DIR%\Scripts\python.exe" (
    "%BASE_PY%" -m venv "%VENV_DIR%"
    if errorlevel 1 (
        echo [ERROR] Failed to create venv at %VENV_DIR%.
        pause
        exit /b 1
    )
)

"%VENV_DIR%\Scripts\python.exe" -m pip install --disable-pip-version-check -r "%REPO_DIR%\requirements.txt"
if errorlevel 1 (
    echo [ERROR] Failed to install dependencies from requirements.txt.
    pause
    exit /b 1
)
echo     OK: Ready at %VENV_DIR%
echo.

REM --- Step 3: Resolve mapped drive to UNC path & register Task Scheduler job ---
echo [3/4] Registering Windows Task Scheduler job (%TASK_NAME%)...
set "TARGET_DIR=%REPO_DIR%"
for /f "usebackq delims=" %%U in (`powershell -NoProfile -ExecutionPolicy Bypass -Command "$p = $env:REPO_DIR; if ($p -match '^([A-Za-z]):(.*)$') { $d = Get-PSDrive -Name $Matches[1] -ErrorAction SilentlyContinue; if ($d -and $d.DisplayRoot) { Write-Output ($d.DisplayRoot + $Matches[2]); exit } }; Write-Output $p"`) do (
    set "TARGET_DIR=%%U"
)

set "SCRIPT_UNC=%TARGET_DIR%\src\export_master_data.py"
set "RUNNER_PY=%VENV_DIR%\Scripts\pythonw.exe"
if not exist "%RUNNER_PY%" set "RUNNER_PY=%VENV_DIR%\Scripts\python.exe"

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
    "$action = New-ScheduledTaskAction -Execute $env:RUNNER_PY -Argument ('\"' + $env:SCRIPT_UNC + '\"');" ^
    "$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date -Hour 7 -Minute 0 -Second 0) -RepetitionInterval (New-TimeSpan -Minutes ([int]$env:INTERVAL_MINUTES));" ^
    "$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 10);" ^
    "Register-ScheduledTask -TaskName $env:TASK_NAME -Action $action -Trigger $trigger -Settings $settings -Description ('Scheduled RFID master data export every ' + $env:INTERVAL_MINUTES + ' minutes') -Force | Out-Null"

if errorlevel 1 (
    echo [ERROR] Failed to register Windows Scheduled Task.
    pause
    exit /b 1
)
echo     OK: Task '%TASK_NAME%' scheduled every %INTERVAL_MINUTES% minutes (starting 07:00)
echo.

REM --- Step 4: Run an initial export check ---
echo [4/4] Running initial verification export...
if not exist "%REPO_DIR%\.env" (
    echo [INFO] .env not found yet. Copy .env.example to .env and fill DB credentials before running.
    pause
    exit /b 0
)

"%VENV_DIR%\Scripts\python.exe" "%SCRIPT_UNC%"
if errorlevel 1 (
    echo [WARNING] Initial export failed. Check export_master_data.log for details.
    pause
    exit /b 1
)

echo.
echo ============================================================
echo   DONE! Host automation is active.
echo ============================================================
pause
exit /b 0
