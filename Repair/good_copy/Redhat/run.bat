@echo off
@rem Created by YOGESHWARAN TL
cd /d "%~dp0"
if exist redhat_daily.py (python redhat_daily.py %*) else (py -3.11 redhat_daily.pyc %*)
pause
