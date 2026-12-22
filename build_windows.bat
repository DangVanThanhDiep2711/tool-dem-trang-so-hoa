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

if not exist "pdf_page_counter_tool.png" (
    if not exist "%USERPROFILE%\Downloads\Gemini_Generated_Image_1f1eb395e7217da9.png" (
        echo Missing app icon: copy the provided PNG to pdf_page_counter_tool.png.
        goto build_failed
    )
    copy /Y "%USERPROFILE%\Downloads\Gemini_Generated_Image_1f1eb395e7217da9.png" "pdf_page_counter_tool.png" >nul
    if errorlevel 1 goto build_failed
)

".venv-build\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto build_failed

".venv-build\Scripts\python.exe" -m unittest discover -s tests -v
if errorlevel 1 goto build_failed

".venv-build\Scripts\python.exe" -m PyInstaller --noconfirm --clean --onefile --windowed --name "PDF page counter tool" --icon=pdf_page_counter_tool.png --add-data "pdf_page_counter_tool.png;." --add-data "supervisor_pdf_counter.ico;." --collect-all cryptography --collect-all pypdfium2 --collect-all pypdfium2_raw app.py
if errorlevel 1 goto build_failed

echo.
echo Build complete: dist\PDF page counter tool.exe
pause
exit /b 0

:build_failed
echo.
echo Build failed. Review the error messages above.
pause
exit /b 1
