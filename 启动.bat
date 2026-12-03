@echo off
cd /d "%~dp0"
python -c "import win32com, requests" 2>nul || pip install -r requirements.txt
start "" pythonw app.py
