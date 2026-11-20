@echo off
@rem Created by YOGESHWARAN TL
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File install_schedule.ps1
pause
