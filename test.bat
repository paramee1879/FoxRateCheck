@echo off
REM Test run: uses sample prices, does NOT open websites.
cd /d "%~dp0"
python run_check.py --test
pause
