@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Starting NUMAP In-House Manager Web App at http://127.0.0.1:8765 ...
echo Please keep this window open while using the web application.
python server.py --open-browser
if errorlevel 1 pause
