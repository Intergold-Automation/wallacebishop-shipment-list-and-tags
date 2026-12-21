@echo off
setlocal
cd /d "%~dp0"

set "PYTHON_EXE=%~dp0python-embed\python.exe"

if not exist "%PYTHON_EXE%" (
    echo [ERROR] Could not find python.exe at: "%PYTHON_EXE%"
    echo Please ensure the "python-embed" folder is inside the project directory.
    pause
    exit /b 1
)

echo Starting Shipment List  PO Confirmation Processor...
"%PYTHON_EXE%" -m streamlit run "%~dp0app.py" --server.headless=false

if errorlevel 1 (
    echo.
    echo [ERROR] Streamlit exited with an error. Check that streamlit, pandas, openpyxl, and xlrd are installed in python-embed.
    pause
)
endlocal