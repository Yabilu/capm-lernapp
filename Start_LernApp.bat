@echo off
title CAPM Lern-App
cd /d "%~dp0"
echo Starte CAPM Lern-App unter http://127.0.0.1:8765 ...
".venv\Scripts\python.exe" "app\server.py"
pause
