@echo off
chcp 65001 >nul
cd /d "%~dp0"
python cardnap.py verify
pause
