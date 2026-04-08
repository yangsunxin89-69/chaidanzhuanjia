@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================================
echo tianqi niubi
echo ============================================================
echo.

echo Checking dependencies...
python -c "import pandas" 2>nul
if %errorlevel% neq 0 (
    echo Installing missing dependencies...
    pip install -r requirements.txt
    if %errorlevel% neq 0 (
        echo.
        echo Failed to install dependencies. Please install manually:
        echo   python.exe -m pip install -r myapp/requirements.txt
        pause
        exit /b 1
    )
    echo.
)

echo Starting program...
echo.
python main.py
pause