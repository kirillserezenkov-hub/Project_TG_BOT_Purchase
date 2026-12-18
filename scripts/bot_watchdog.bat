@echo off
chcp 65001 >nul
cd /d "%~dp0.."
if exist ".venv\Scripts\python.exe" set PY=.venv\Scripts\python.exe
if not defined PY set PY=python
:loop
%PY% bot\wafer_bot.py
echo [%date% %time%] bot exited, restart in 10s >> logs\watchdog.log
ping -n 11 127.0.0.1 >nul
goto loop
