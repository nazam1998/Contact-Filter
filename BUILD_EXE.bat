@echo off
REM ============================================================
REM  One-click builder for "Contact Location Filter"
REM  Run this ONCE on any Windows PC that has Python installed.
REM  It produces a standalone .exe in the "dist" folder.
REM  After that, you only need to share the single .exe file.
REM ============================================================

title Building Contact Location Filter...

echo.
echo  ============================================================
echo   Contact Location Filter - EXE Builder
echo  ============================================================
echo.

REM --- Check that Python is available ---
python --version >nul 2>&1
if errorlevel 1 (
    echo  [ERROR] Python is not installed or not on PATH.
    echo.
    echo  Please install Python 3 from:  https://www.python.org/downloads/
    echo  During install, TICK the box "Add Python to PATH", then
    echo  run this file again.
    echo.
    pause
    exit /b 1
)

echo  [1/3] Python found. Installing the build tool (PyInstaller)...
echo.
python -m pip install --upgrade pip >nul 2>&1
python -m pip install pyinstaller
if errorlevel 1 (
    echo.
    echo  [ERROR] Could not install PyInstaller. Check your internet
    echo  connection and try again.
    echo.
    pause
    exit /b 1
)

echo.
echo  [2/3] Building the executable. This can take a minute...
echo.
python -m PyInstaller --onefile --windowed --name "ContactLocationFilter" contact_location_filter.py
if errorlevel 1 (
    echo.
    echo  [ERROR] Build failed. Make sure this .bat file is in the
    echo  SAME folder as contact_location_filter.py
    echo.
    pause
    exit /b 1
)

echo.
echo  [3/3] Done!
echo.
echo  ============================================================
echo   SUCCESS
echo  ============================================================
echo.
echo  Your program is here:
echo      dist\ContactLocationFilter.exe
echo.
echo  You can copy that single .exe file to any Windows PC and
echo  double-click it. No Python needed on that PC.
echo.
pause
