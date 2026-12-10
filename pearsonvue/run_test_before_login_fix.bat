@echo off
@rem Created by YOGESHWARAN TL
rem Test: make today's Excel file only, do not send on WhatsApp
cd /d "%~dp0"
call "%~dp0security_check.bat" || exit /b 1
if exist pvue_daily.py (python pvue_daily.py --no-whatsapp %*) else (py -3.11 pvue_daily.pyc --no-whatsapp %*)
pause
