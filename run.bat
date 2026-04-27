@echo off
echo ========================================================
echo  DEFENCE STANDARDISATION BENGALURU — REPORT SYSTEM
echo  Developed by: Cobra Tech, ABVGIET Shimla
echo ========================================================
echo.

REM Activate virtual environment
call "..\.venv\Scripts\activate.bat"

REM Install dependencies if needed
pip install -r requirements.txt --quiet

REM Launch Flask
echo Starting server at http://127.0.0.1:5000
echo Press Ctrl+C to stop.
echo.
"c:\Users\ansal\OneDrive\Desktop\VS COde\Defence\.venv\Scripts\python.exe" app.py
pause