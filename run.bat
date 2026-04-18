@echo off
REM ----------------------------------------------------------
REM PaperFlow — local PDF <-> Word converter
REM Double-click this file to start the server.
REM ----------------------------------------------------------

cd /d "%~dp0"

echo.
echo === Checking dependencies ===
python -m pip install -r requirements.txt --quiet --disable-pip-version-check
if errorlevel 1 (
    echo.
    echo Failed to install dependencies. See messages above.
    pause
    exit /b 1
)

echo.
echo === Starting server ===
python app.py

pause
