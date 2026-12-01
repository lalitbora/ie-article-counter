@echo off
title The Indian Express - GSC Dashboard GitHub Deployer
color 0A
cls
echo ======================================================================
echo    THE INDIAN EXPRESS - GSC DASHBOARD GITHUB DEPLOYER
echo ======================================================================
echo.
echo  Is script se aap dashboard ko GitHub par daal kar 
echo  Streamlit Community Cloud (https://share.streamlit.io) par
echo  permanent 24/7 public URL bana sakte hain!
echo.
echo ======================================================================

cd /d "%~dp0"

git status >nul 2>&1
if %errorlevel% neq 0 (
    echo Initializing Git repository...
    git init
    git branch -M main
)

git add .
git commit -m "Deploy Indian Express GSC Dashboard"
echo.
echo Repository is ready to push to your GitHub!
echo Run: git remote add origin ^<your-github-repo-url^>
echo Then run: git push -u origin main
echo.
pause
