@echo off
chcp 65001 >nul 2>&1
echo ========================================
echo Excel Data to PPT Filler - Build Script
echo ========================================
echo.

REM Install dependencies
echo Installing dependencies...
pip install openpyxl python-pptx Pillow pywin32 pyinstaller

REM Get Python path
for /f "delims=" %%i in ('python -c "import sys; print(sys.prefix)") do set PYTHON_PREFIX=%%i
echo Python prefix: %PYTHON_PREFIX%

REM Build
echo.
echo Building executable...

pyinstaller ^
    --onefile ^
    --windowed ^
    --noupx ^
    --name "ExcelPPTFiller" ^
    --paths "%PYTHON_PREFIX%\DLLs" ^
    --paths "%PYTHON_PREFIX%\Lib" ^
    --paths "%PYTHON_PREFIX%\Lib\site-packages\win32\lib" ^
    --paths "%PYTHON_PREFIX%\Lib\site-packages\win32comext\axscript" ^
    --hidden-import=openpyxl ^
    --hidden-import=pptx ^
    --hidden-import=PIL ^
    --hidden-import=win32com ^
    --hidden-import=win32api ^
    --hidden-import=win32gui ^
    --hidden-import=win32con ^
    --hidden-import=tkinter ^
    excel_ppt_filler.py

echo.
echo ========================================
echo Build completed!
echo Output: dist\ExcelPPTFiller.exe
echo ========================================
pause
