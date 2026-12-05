@echo off
setlocal
cd /d "%~dp0"

if not exist .venv-win (
    python -m venv .venv-win
)

set "PY_EXE=%~dp0.venv-win\Scripts\python.exe"
if not exist "%PY_EXE%" set "PY_EXE=python"

rem Test whether Device Guard allows the venv python.exe; fall back to system python if blocked
"%PY_EXE%" -c "import sys" >nul 2>&1
if errorlevel 1 (
    echo [WARN] Venv python.exe blocked or failed; falling back to system python...
    set "PY_EXE=python"
)

"%PY_EXE%" -m pip install --upgrade pip
"%PY_EXE%" -m pip install -r requirements.txt
"%PY_EXE%" -m PyInstaller --noconfirm --clean CrizacSheetSync.spec

echo.
echo Build complete: dist\CrizacSheetSync\CrizacSheetSync.exe
pause
