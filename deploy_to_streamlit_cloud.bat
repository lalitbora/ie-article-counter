@echo off
title The Indian Express - Streamlit Cloud Deployment Helper
color 0A
cls
echo ======================================================================
echo    THE INDIAN EXPRESS - STREAMLIT COMMUNITY CLOUD DEPLOYMENT
echo ======================================================================
echo.
echo  Yeh script aapke poore dashboard code ko GitHub par push karegi
echo  aur Streamlit Community Cloud (https://share.streamlit.io) par
echo  permanent 24/7 Public URL (https://...streamlit.app) banane ke liye
echo  page open karegi!
echo.
echo ======================================================================
echo.

cd /d "%~dp0"

echo [1/3] Adding files to Git repository...
git add .

echo [2/3] Committing changes...
git commit -m "Deploy Indian Express GSC Analytics Dashboard to Streamlit Cloud"

echo [3/3] Pushing to GitHub (origin main)...
git push origin main

echo.
echo ======================================================================
echo  GitHub par code successfully upload ho gaya hai!
echo ======================================================================
echo.
echo  Ab Streamlit Community Cloud par 1-Click Deployment ke liye:
echo.
echo  1. Browser mai 'https://share.streamlit.io/' khulega
echo  2. 'Create app' par click karein
echo  3. Repository: lalitbora/ie-article-counter (ya aapka repo)
echo  4. Branch: main
echo  5. Main file path: streamlit_app.py
echo  6. 'Deploy!' par click karein
echo.
echo  Aapka permanent public link (e.g. https://indianexpress-gsc.streamlit.app)
echo  2 minute mai ready ho jayega!
echo ======================================================================
echo.

start https://share.streamlit.io/

pause
