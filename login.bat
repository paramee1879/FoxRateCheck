@echo off
REM ONE TIME: opens the robot's Chrome so you can sign in to Trip.com and pass Expedia's check.
cd /d "%~dp0"
python robot.py --login
pause
