@echo off
@rem Created by YOGESHWARAN TL
cd /d "%~dp0"
call "%~dp0security_check.bat" || exit /b 1
if exist main.py (python main.py %*) else (python main.pyc %*)
pause
