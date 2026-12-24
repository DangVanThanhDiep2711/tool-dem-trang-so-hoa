@echo off
setlocal
cd /d "%~dp0"

where py >nul 2>nul
if errorlevel 1 (
    echo Python Launcher was not found. Install Python 3 before building.
    pause
    exit /b 1
)

if not exist ".venv-build\Scripts\python.exe" (
    py -3 -m venv .venv-build
    if errorlevel 1 goto build_failed
)

".venv-build\Scripts\python.exe" -m pip install --upgrade pip
if errorlevel 1 goto build_failed

if not exist "supervisor_pdf_counter.ico" (
    echo Missing app icon: supervisor_pdf_counter.ico
    goto build_failed
)

".venv-build\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto build_failed

".venv-build\Scripts\python.exe" -m unittest discover -s tests -v
if errorlevel 1 goto build_failed

".venv-build\Scripts\python.exe" -m PyInstaller --noconfirm --clean --onefile --windowed --name "PDF Page Counter v1" --icon=supervisor_pdf_counter.ico --add-data "supervisor_pdf_counter.ico;." --collect-all cryptography --collect-all pypdfium2 --collect-all pypdfium2_raw app.py
if errorlevel 1 goto build_failed

echo.
echo Build complete: dist\PDF Page Counter v1.exe
pause
exit /b 0

:build_failed
echo.
echo Build failed. Review the error messages above.
pause
exit /b 1
