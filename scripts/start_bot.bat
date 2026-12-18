@echo off
chcp 65001 >nul
cd /d "%~dp0.."
python bot\wafer_bot.py
pause
