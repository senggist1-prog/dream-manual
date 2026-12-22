@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "F=%~1"
if "%F%"=="" set /p F=엑셀 파일을 이 창에 끌어다 놓고 Enter 를 누르세요: 
set "F=%F:"=%"
set "D="
set /p D=납입일만 처리하려면 숫자(예: 20)를 입력, 전체는 그냥 Enter: 
echo [실제 결제 모드] 실제로 카드 결제가 진행됩니다.
if "%D%"=="" (python cardnap.py run "%F%" --live) else (python cardnap.py run "%F%" --live --day %D%)
pause
