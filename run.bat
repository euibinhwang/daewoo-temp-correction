@echo off
cd /d "%~dp0"

echo.
echo  ============================================
echo  Daewoo E^&C - Temp Correction System
echo  http://localhost:5000
echo  ============================================
echo.

python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python not found. Install Python 3.10+ and check "Add to PATH"
    pause
    exit /b 1
)

echo Installing packages...
python -m pip install flask requests numpy openpyxl -q --trusted-host pypi.org --trusted-host files.pythonhosted.org

echo.
if not exist "station_info.json" (
    echo [INFO] Loading station data... please wait 30-60 seconds.
    python update_stations.py
    echo.
)

echo Server starting...
echo Open browser: http://localhost:5000
echo Press Ctrl+C to stop.
echo.

start "" "http://localhost:5000"
python app.py
pause
