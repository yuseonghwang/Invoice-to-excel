@echo off
setlocal
cd /d "%~dp0"

echo ============================================================
echo   InvoiceToExcel v1.0 - one-click EXE build script
echo ============================================================
echo.

set PY_CMD=
where python >nul 2>nul && set PY_CMD=python
if not defined PY_CMD (
    where py >nul 2>nul && set PY_CMD=py -3
)
if not defined PY_CMD (
    echo [ERROR] Python 3 was not found in PATH.
    echo         Install Python 3.10 or newer from https://www.python.org/downloads/
    echo         and tick "Add python.exe to PATH" during setup.
    pause
    exit /b 1
)

echo [1/4] Upgrading pip ...
%PY_CMD% -m pip install --upgrade pip
if errorlevel 1 (
    echo [ERROR] pip upgrade failed.
    pause
    exit /b 1
)

echo.
echo [2/4] Installing packages from requirements.txt ...
%PY_CMD% -m pip install -r requirements.txt pyinstaller
if errorlevel 1 (
    echo [ERROR] pip install failed. Check your internet connection.
    pause
    exit /b 1
)

echo.
echo [3/4] Building EXE with PyInstaller (--onefile --windowed) ...
%PY_CMD% -m PyInstaller --noconfirm --clean --onefile --windowed ^
    --name "InvoiceToExcel" ^
    --collect-submodules pdfplumber ^
    --collect-data pdfminer ^
    --collect-submodules pypdf ^
    --add-data "samples;samples" ^
    main.py
if errorlevel 1 (
    echo [ERROR] PyInstaller build failed.
    pause
    exit /b 1
)

if not exist "dist\InvoiceToExcel.exe" (
    echo [ERROR] dist\InvoiceToExcel.exe was not created.
    pause
    exit /b 1
)

echo.
echo [4/4] Done!
echo       EXE file: %cd%\dist\InvoiceToExcel.exe
echo.
echo Double-click dist\InvoiceToExcel.exe to run.
pause
endlocal
