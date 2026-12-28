@echo off
REM Hermes Chat launcher — port 7676
cd /d D:\blil\hermes_chat
if not exist logs mkdir logs
echo Starting Hermes Chat on http://localhost:7676 ...
start "Hermes Chat" /min python app.py >> logs\app.log 2>&1
timeout /t 3 >nul
echo Open http://localhost:7676 (login: admin / admin)