@echo off
rem ============================================================
rem  Order Tool - local build entry (v1.3.0+)
rem  Prepares a Python 3.10 venv, then runs build.py (same script as GitHub Actions).
rem  Preferred: GitHub Actions workflow "build-windows" (see docs/RUNBOOK.md).
rem  Requires: Python 3.10 installed with the "py" launcher.
rem  NOTE: keep this file pure ASCII, no BOM (cmd.exe reads it with the ANSI code page).
rem ============================================================
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [1/2] Creating .venv with Python 3.10 ...
    py -3.10 -m venv .venv
    if errorlevel 1 (
        echo [X] Python 3.10 not found. Install Python 3.10 with the "py launcher" option.
        pause
        exit /b 1
    )
)
echo [1/2] Installing pinned dependencies from requirements-dev.txt ...
.venv\Scripts\python.exe -m pip install -q --upgrade pip
.venv\Scripts\python.exe -m pip install -q -r requirements-dev.txt
if errorlevel 1 (
    echo [X] Dependency installation failed.
    pause
    exit /b 1
)

echo [2/2] Running build.py: tests, PyInstaller, packaging, selftest, zip ...
set PYTHONUTF8=1
.venv\Scripts\python.exe build.py %*
if errorlevel 1 (
    echo [X] Build failed, see output above.
    pause
    exit /b 1
)
echo.
echo Done. Packages are in dist\
pause
