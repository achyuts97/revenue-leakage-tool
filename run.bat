@echo off
cd /d C:\Users\achyu\Desktop\Claude\Revenue leakage\MVP
echo ============================================================
echo   Profit Intelligence Platform - Revenue Leakage Engine
echo ============================================================
echo.
echo Installing dependencies...
python -m pip install -r requirements.txt
echo.
echo Starting server...
echo Open your browser at: http://127.0.0.1:5000
echo.
python app.py
pause
