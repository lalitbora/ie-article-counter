@echo off
title Launch GSC Analytics Pro
cd /d "%~dp0\GSC Dashboard"
echo =====================================================================
echo       Google Search Console (GSC) Enterprise Analytics Pro
echo =====================================================================
echo.
echo Launching interactive Streamlit analytics dashboard...
echo Accessible locally at: http://localhost:8501
echo.
python -m streamlit run app.py
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [ERROR] Dashboard exited unexpectedly. Please verify your Python installation.
    pause
)
