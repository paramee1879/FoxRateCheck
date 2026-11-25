@echo off
REM One-time setup. No admin rights needed.
REM Before this: install Python from python.org (tick "Add python.exe to PATH").
cd /d "%~dp0"
python -m pip install --user openpyxl playwright pywin32 streamlit pandas
python -m playwright install chromium
echo.
echo Setup finished. Now run test.bat
pause
