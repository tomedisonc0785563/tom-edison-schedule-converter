@echo off
REM Builds Tom Edison Schedule Converter - a folder anyone can run.
REM
REM What it does:
REM   1. Installs PyInstaller (the packager) into your .venv.
REM   2. Finds Tesseract on your computer and bundles the whole
REM      Tesseract folder INSIDE the app, so the person you give it
REM      to does NOT need Python, Tesseract or anything else installed.
REM   3. Builds dist\"Tom Edison Schedule Converter"\ - the program
REM      folder, with "Tom Edison Schedule Converter.exe" inside it.
REM
REM The build is a folder now (--onedir), not one file: a single
REM file extracts ~150 MB to Temp on every launch, which is slow,
REM and the Microsoft Store (MSIX) packaging wraps a folder, not a
REM single file. See packaging\README.md for the Store steps.
REM
REM Run it from VS Code's terminal in this folder, or double-click it:
REM   build.bat
REM
REM IMPORTANT: a Windows .exe can only be built on Windows, so this
REM runs on your PC, not on a Mac or on the web. First build takes a
REM few minutes; later builds are faster.

setlocal
cd /d "%~dp0"

REM --- pick the Python to use: the project's .venv if it exists ---
if exist ".venv\Scripts\python.exe" (
    set "PY=.venv\Scripts\python.exe"
) else (
    set "PY=python"
)
%PY% --version >nul 2>&1
if errorlevel 1 (
    echo Python was not found. Install Python 3.11+ and tick "Add python.exe to PATH",
    echo then run this file again.
    pause
    exit /b 1
)

echo Installing PyInstaller...
%PY% -m pip install --quiet --upgrade pyinstaller
if errorlevel 1 (
    echo Could not install PyInstaller. Check your internet connection and try again.
    pause
    exit /b 1
)

echo Installing the app's packages (including Google Sheets)...
%PY% -m pip install --quiet -r requirements.txt
if errorlevel 1 (
    echo Could not install the packages. Check your internet connection and try again.
    pause
    exit /b 1
)

REM --- find Tesseract so it can be bundled ---
set "TESS_DIR="
for /f "delims=" %%T in ('where tesseract 2^>nul') do (
    for %%D in ("%%T") do set "TESS_DIR=%%~dpD"
)
if not defined TESS_DIR (
    if exist "C:\Program Files\Tesseract-OCR\tesseract.exe" (
        set "TESS_DIR=C:\Program Files\Tesseract-OCR\"
    )
)
REM strip the trailing backslash for --add-data
if defined TESS_DIR (
    if "%TESS_DIR:~-1%"=="\" set "TESS_DIR=%TESS_DIR:~0,-1%"
)

if defined TESS_DIR (
    echo Found Tesseract at: %TESS_DIR%
    echo It will be bundled inside the .exe, so the other person needs nothing installed.
) else (
    echo WARNING: Tesseract was not found on this computer.
    echo The .exe will still build, but it will only work on computers
    echo that have Tesseract installed. Install Tesseract, then run this again.
)

echo.
echo Building Tom Edison Schedule Converter - this takes a few minutes the first time...
if defined TESS_DIR (
    %PY% -m PyInstaller --noconfirm --clean --windowed --onedir --name "Tom Edison Schedule Converter" --add-data "%TESS_DIR%;tesseract" app.py
) else (
    %PY% -m PyInstaller --noconfirm --clean --windowed --onedir --name "Tom Edison Schedule Converter" app.py
)
if errorlevel 1 (
    echo The build failed - see the error above.
    pause
    exit /b 1
)

echo.
echo Done! The app is here:
echo   %CD%\dist\Tom Edison Schedule Converter\Tom Edison Schedule Converter.exe
echo.
echo Give that whole folder to the other person - by USB stick, Google
echo Drive, email, whatever (zip the folder first if you send it).
echo They open the folder and double-click
echo "Tom Edison Schedule Converter.exe". No install, no Python,
echo no Tesseract needed on their computer.
echo.
echo Note: the first time they run it, Windows may show "Windows protected
echo your PC" because the file is new and unsigned. They click "More info"
echo and then "Run anyway". That is normal for a home-made app - and it
echo goes away entirely once the app is in the Microsoft Store
echo (see packaging\README.md).
echo.
pause
