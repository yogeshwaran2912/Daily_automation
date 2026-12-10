@echo off
@rem Created by YOGESHWARAN TL
rem Started by Windows Task Scheduler at 12:00 AM - runs without waiting for a key press
cd /d "%~dp0"
call "%~dp0security_check.bat" || exit /b 1
if exist run_daily.py (py -3.11 run_daily.py --nightly) else if exist run_daily.pyc (py -3.11 run_daily.pyc --nightly) else (if exist pvue_daily.py (python pvue_daily.py --nightly) else (py -3.11 pvue_daily.pyc --nightly))
