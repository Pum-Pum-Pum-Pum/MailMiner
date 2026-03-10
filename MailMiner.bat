@echo off
REM Launch MailMiner pipeline from project root
REM Double-click this file to run "process_emails.py" in the .venv for this project

REM Change directory to script location (in case user runs from elsewhere)
cd /d "%~dp0"

REM Activate venv and run the script
.venv\Scripts\python process_emails.py

REM Hold window open if script exits immediately (optional, can comment out if not wanted)
pause
