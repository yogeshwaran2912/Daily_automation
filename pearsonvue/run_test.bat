@echo off
@rem Created by YOGESHWARAN TL
rem Test: make today's Excel file only, do not send on WhatsApp
cd /d "%~dp0"
call "%~dp0security_check.bat" || exit /b 1
if exist run_daily.py (py -3.11 run_daily.py --no-whatsapp %*) else if exist run_daily.pyc (py -3.11 run_daily.pyc --no-whatsapp %*) else (if exist pvue_daily.py (python pvue_daily.py --no-whatsapp %*) else (py -3.11 pvue_daily.pyc --no-whatsapp %*))
pause
