@echo off
@rem Created by YOGESHWARAN TL
cd /d "%~dp0"
call "%~dp0security_check.bat" || exit /b 1
if exist redhat_daily.py (python redhat_daily.py %*) else (py -3.11 redhat_daily.pyc %*)
pause
