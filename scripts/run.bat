@echo off
setlocal
rem  Starts the app from source. Any arguments are passed to main.py,
rem  e.g.  scripts\run.bat "C:\Slides\deck.pptx"
cd /d "%~dp0.."
if not exist ".venv\Scripts\pythonw.exe" (
    echo The virtual environment is missing. Running setup first ...
    call "%~dp0setup.bat" || exit /b 1
)
start "" ".venv\Scripts\pythonw.exe" main.py %*
endlocal
