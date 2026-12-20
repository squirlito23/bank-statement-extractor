@echo off
setlocal
REM Drag and drop any statement folder, PDF, or .zip onto this file to extract 100% offline!
if "%~1"=="" (
    echo Usage: Drag and drop a folder, PDF, or .zip onto extract.bat
    echo    or: extract.bat "C:\path\to\statements"
    pause
    exit /b 1
)
"%~dp0.venv\Scripts\python.exe" "%~dp0extract_statements.py" %*
echo.
pause
