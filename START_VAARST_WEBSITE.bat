@echo off
cd /d "%~dp0"
echo Running Vaarst Volvo + Hydrema Productivity Platform...
python -m pip install -r requirements.txt
if errorlevel 1 (
  echo Dependency installation failed. Check Python and your internet connection.
  pause
  exit /b 1
)
python -m streamlit run app.py
pause
