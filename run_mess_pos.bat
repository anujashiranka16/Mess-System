@echo off
title KDU Mess POS System
cd /d "%~dp0"
start "" python app.py
timeout /t 2 /nobreak >nul
start chrome --app=http://127.0.0.1:5000
exit