@echo off
@rem Created by YOGESHWARAN TL
cd /d "%~dp0"
call "%~dp0security_check.bat" || exit /b 1
if exist pvue_daily.py (python pvue_daily.py %*) else (py -3.11 pvue_daily.pyc %*)
pause
