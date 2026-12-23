@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 팝업 문구 모양을 다시 기록합니다.
echo   1 = 카드승인 결과 화면      2 = "수납처리 되었습니다." 팝업
set /p N=번호를 입력하세요: 
if "%N%"=="1" python cardnap.py learn approve_ok
if "%N%"=="2" python cardnap.py learn receipt_ok
pause
