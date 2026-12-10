@echo off
@rem Created by YOGESHWARAN TL
cd /d "%~dp0"
set "PY=python"
py -3.11 -c "pass" >nul 2>&1 && set "PY=py -3.11"
%PY% security.py unblock
pause
