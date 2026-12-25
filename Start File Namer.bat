@echo off
cd /d "%~dp0"
for /f "tokens=5" %%p in ('netstat -ano ^| findstr ":8767 " ^| findstr LISTENING') do taskkill /pid %%p /f >nul 2>&1
start "" http://127.0.0.1:8767/?v=%random%
python -m http.server 8767 --bind 127.0.0.1
