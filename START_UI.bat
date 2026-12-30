@echo off
cd /d "%~dp0"
REM Use Python 3.11 (same interpreter as streamlit in this project)
set PY=py -3.11
echo Installing dependencies...
%PY% -m pip install -q -r requirements.txt
echo.
echo Starting Time Watch vs Manual Attendance UI...
echo.
echo Opening http://localhost:8501 in your browser...  (if busy, use http://localhost:8502)
echo.
start "" http://localhost:8501
%PY% -m streamlit run attendance_ui.py --server.port 8501 --server.headless true 2>nul
if errorlevel 1 (
    echo Port 8501 busy - starting on 8502 instead...
    start "" http://localhost:8502
    %PY% -m streamlit run attendance_ui.py --server.port 8502 --server.headless true
)
pause
