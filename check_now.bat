@echo off
cd /d "%~dp0"
".venv\Scripts\python.exe" "main.py" --check-now --all
pause
