@echo off
cd /d "%~dp0"
if not exist ".venv" (
  echo Creating Python virtual environment...
  py -m venv .venv
)
call .venv\Scripts\activate.bat
python -m pip install --upgrade pip
pip install -r requirements.txt
cd ..
python Python\app.py
pause
