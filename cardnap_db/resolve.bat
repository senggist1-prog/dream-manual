@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "F=%~1"
if "%F%"=="" set /p F=엑셀 파일을 이 창에 끌어다 놓고 Enter 를 누르세요: 
set "F=%F:"=%"
python cardnap.py resolve "%F%"
pause
