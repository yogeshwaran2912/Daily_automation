@echo off
@rem Created by YOGESHWARAN TL
cd /d "%~dp0"
call "%~dp0security_check.bat" || exit /b 1
if exist run_daily.py (py -3.11 run_daily.py %*) else if exist run_daily.pyc (py -3.11 run_daily.pyc %*) else (if exist pvue_daily.py (python pvue_daily.py %*) else (py -3.11 pvue_daily.pyc %*))
pause
