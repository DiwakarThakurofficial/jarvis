@echo off
cd /d "C:\Users\pc\OneDrive\Desktop\JarvisAI"
start "" .venv\Scripts\python.exe jarvis.py
timeout /t 7 /nobreak >nul
start "" "http://localhost:5000"
exit
