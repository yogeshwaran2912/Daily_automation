@echo off
@rem Created by YOGESHWARAN TL
@rem Shared password gate for all manual runs. The nightly chain sets AUTOMATION_CHAIN=1,
@rem so it checks the lock silently instead of asking for a password.
set "PY=python"
py -3.11 -c "pass" >nul 2>&1 && set "PY=py -3.11"
if "%AUTOMATION_CHAIN%"=="1" (
  %PY% "%~dp0security.py" gate
) else (
  %PY% "%~dp0security.py" require
)
exit /b %errorlevel%
