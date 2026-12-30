@echo off
cd /d "%~dp0"
set PY=py -3.11
echo Generating today's daily tracker (Excel + PDF + Email)...
echo This takes about 1-2 minutes...
%PY% generate_today_tracker.py
echo.
echo Files saved in: Daily Trackers\
explorer "Daily Trackers"
pause
