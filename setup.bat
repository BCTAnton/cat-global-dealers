@echo off
rem One-time setup. Double-click this file, or run it from a command prompt.
rem It creates the .venv folder, installs the Python packages and runs the tests.
rem Git and GitHub are not needed.

cd /d "%~dp0"
echo.
echo === Dealer locations project: one-time setup ===
echo Folder: %CD%
echo.

if exist ".venv\Scripts\python.exe" goto install

echo Creating the Python environment (.venv)...
py -3.15 -m venv .venv >nul 2>nul
if not exist ".venv\Scripts\python.exe" python -m venv .venv
if not exist ".venv\Scripts\python.exe" (
    echo.
    echo ERROR: Python 3.15 was not found.
    echo Install it from https://www.python.org/downloads/ and tick
    echo "Add python.exe to PATH" in the installer, then run setup.bat again.
    goto fail
)

:install
echo Installing packages (needs an internet connection, takes a few minutes)...
".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -q -r requirements.txt
if errorlevel 1 (
    echo.
    echo ERROR: Package install failed. Check your internet connection and run setup.bat again.
    goto fail
)

echo Running the tests...
".venv\Scripts\python.exe" -m unittest discover -s tests
if errorlevel 1 (
    echo.
    echo ERROR: Some tests failed. See the messages above.
    goto fail
)

echo.
echo === Setup complete. ===
echo Run scripts like this, from this folder:
echo   .venv\Scripts\python.exe fill_counties.py --dry-run
echo See README.md, section 4, for every task.
if not defined NOPAUSE pause
exit /b 0

:fail
if not defined NOPAUSE pause
exit /b 1
