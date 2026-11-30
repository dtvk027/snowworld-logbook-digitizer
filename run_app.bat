@echo off
setlocal
cd /d "%~dp0"

echo ==============================================
echo   Daily Logbook Digitizer (Streamlit + Gemini)
echo ==============================================
echo.

if not exist ".env" (
    echo [WARNING] .env file not found!
    echo Please copy .env.example to .env and add your free GEMINI_API_KEY.
    echo Opening app anyway so you can see setup status...
    echo.
)

if exist ".venv\Scripts\python.exe" (
    set "PYTHON_EXE=.venv\Scripts\python.exe"
) else if exist "venv\Scripts\python.exe" (
    set "PYTHON_EXE=venv\Scripts\python.exe"
) else (
    set "PYTHON_EXE=python"
)

echo Starting app using %PYTHON_EXE%...
"%PYTHON_EXE%" -m streamlit run app.py

if errorlevel 1 (
    echo.
    echo [ERROR] Failed to start the app. Make sure dependencies are installed:
    echo   pip install -r requirements.txt
    pause
)
endlocal
