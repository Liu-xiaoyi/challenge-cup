@echo off
title Challenge Cup Material Audit Tool

echo ============================================
echo   Challenge Cup Material Audit Tool
echo ============================================
echo.

set "PY="
where python >nul 2>nul && set "PY=python"
if not defined PY (
    where py >nul 2>nul && set "PY=py"
)
if not defined PY (
    echo ERROR: Python not found on this computer.
    echo Please install Python 3.10+ from python.org first.
    pause
    exit /b 1
)

echo Found Python: %PY%

set "APPDIR=%~dp0"
if exist "%~dp0launcher.py" goto :foundapp
for /d %%D in ("%~dp0*") do (
    if exist "%%D\launcher.py" set "APPDIR=%%D\"
)
:foundapp

%PY% -c "import docx,fitz,PIL,openpyxl,rapidocr_onnxruntime" >nul 2>nul
if errorlevel 1 (
    echo First run: installing dependencies. Please wait 5-10 minutes...
    %PY% -m pip install python-docx PyMuPDF Pillow openpyxl rapidocr_onnxruntime --disable-pip-version-check
    if errorlevel 1 (
        echo Installation failed. Check your network and try again.
        pause
        exit /b 1
    )
)

echo Starting. Keep this window open while using the tool.
echo If browser does not open, visit: http://127.0.0.1:8765/
echo.
%PY% "%APPDIR%launcher.py"
pause
