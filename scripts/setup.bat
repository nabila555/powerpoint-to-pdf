@echo off
setlocal EnableExtensions
rem ---------------------------------------------------------------------------
rem  Creates .venv and installs all dependencies (runtime + dev/build tools).
rem  Usage:  scripts\setup.bat
rem ---------------------------------------------------------------------------
cd /d "%~dp0.."

set "PY="
where py >nul 2>nul && (
    for %%V in (3.13 3.12 3.11 3.10) do (
        if not defined PY py -%%V -c "import sys" >nul 2>nul && set "PY=py -%%V"
    )
)
if not defined PY (
    where python >nul 2>nul && set "PY=python"
)
if not defined PY (
    echo [ERROR] Python 3.10 - 3.13 was not found. Install it from https://www.python.org/downloads/
    echo         and tick "Add python.exe to PATH" during setup.
    exit /b 1
)
echo Using Python: %PY%

if not exist ".venv\Scripts\python.exe" (
    echo Creating virtual environment in .venv ...
    %PY% -m venv .venv || (echo [ERROR] Could not create the virtual environment. & exit /b 1)
)

echo Installing dependencies ...
".venv\Scripts\python.exe" -m pip install --upgrade pip || exit /b 1
".venv\Scripts\python.exe" -m pip install -r requirements-dev.txt || (
    echo [ERROR] Dependency installation failed. & exit /b 1
)

echo.
".venv\Scripts\python.exe" main.py --check
if errorlevel 1 (
    echo.
    echo [WARNING] LibreOffice was not found. Install it before converting:
    echo           winget install --id TheDocumentFoundation.LibreOffice -e
)
echo.
echo Setup complete. Start the app with:  scripts\run.bat
endlocal
