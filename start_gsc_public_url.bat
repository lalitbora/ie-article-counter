@echo off
title The Indian Express - GSC Dashboard Public Live URL
color 0B
cls
echo ======================================================================
echo       THE INDIAN EXPRESS - GSC DASHBOARD PUBLIC LIVE URL
echo ======================================================================
echo.
echo  Starting local Streamlit dashboard and connecting Cloudflare Tunnel...
echo  (Isme KOI PASSWORD NAHI maangega! 100%% Free & Secure HTTPS URL banega!)
echo.
echo ======================================================================

cd /d "%~dp0\GSC Dashboard"

:: Start local streamlit server in background
start /b python -m streamlit run app.py --server.port=8501 --server.headless=true

:: Wait 3 seconds for Streamlit server to start
timeout /t 3 /nobreak >nul

echo.
echo [OK] Local server active on http://localhost:8501
echo.
echo ======================================================================
echo  GENERATING PUBLIC HTTPS LIVE URL VIA CLOUDFLARE...
echo  (Neeche diye gaye 'https://....trycloudflare.com' link ko copy karke
echo   apni Indian Express team ko share karein!)
echo ======================================================================
echo.

cd /d "%~dp0"
cloudflared.exe tunnel --url http://localhost:8501

pause
