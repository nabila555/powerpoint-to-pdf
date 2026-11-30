@echo off
setlocal EnableExtensions
rem ---------------------------------------------------------------------------
rem  Builds a Windows executable with PyInstaller.
rem    scripts\build.bat            -> dist\PowerPointToPDF\PowerPointToPDF.exe (one-folder, fast start)
rem    scripts\build.bat onefile    -> dist\PowerPointToPDF.exe               (single file, slower start)
rem  LibreOffice is NOT bundled; users must install it separately.
rem ---------------------------------------------------------------------------
cd /d "%~dp0.."

if not exist ".venv\Scripts\python.exe" (
    call "%~dp0setup.bat" || exit /b 1
)
set "PYTHON=.venv\Scripts\python.exe"

set "MODE=--onedir"
if /i "%~1"=="onefile" set "MODE=--onefile"

echo Running tests before building ...
"%PYTHON%" -m pytest -q || (echo [ERROR] Tests failed - build aborted. & exit /b 1)

if not exist "assets\icons\app.ico" "%PYTHON%" scripts\make_icon.py

echo Building (%MODE%) ...
"%PYTHON%" -m PyInstaller --noconfirm --clean --windowed %MODE% ^
    --name PowerPointToPDF ^
    --icon assets\icons\app.ico ^
    --add-data "assets;assets" ^
    --exclude-module PySide6.QtWebEngineCore ^
    --exclude-module PySide6.QtWebEngineWidgets ^
    --exclude-module PySide6.Qt3DCore ^
    --exclude-module PySide6.QtQuick ^
    --exclude-module PySide6.QtQml ^
    --exclude-module PySide6.QtMultimedia ^
    --exclude-module PySide6.QtCharts ^
    --exclude-module PySide6.QtDataVisualization ^
    --exclude-module PySide6.QtPdf ^
    --exclude-module tkinter ^
    --exclude-module pytest ^
    --exclude-module pptx ^
    main.py || (echo [ERROR] PyInstaller failed. & exit /b 1)

echo.
if /i "%MODE%"=="--onefile" (
    echo Built: dist\PowerPointToPDF.exe
) else (
    echo Built: dist\PowerPointToPDF\PowerPointToPDF.exe
    echo Optional installer: compile installer\PowerPointToPDF.iss with Inno Setup 6.
)
endlocal
