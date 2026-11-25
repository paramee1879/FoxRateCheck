@echo off
REM Opens the Fox Rate Check web page in your browser.
cd /d "%~dp0"
python -m streamlit run app.py
