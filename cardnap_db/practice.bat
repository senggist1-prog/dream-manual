@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "F=%~1"
if "%F%"=="" set /p F=엑셀 파일을 이 창에 끌어다 놓고 Enter 를 누르세요: 
set "F=%F:"=%"
echo [연습 모드] 저장 버튼은 누르지 않고 1건만 입력해 봅니다.
python cardnap.py run "%F%"
pause
