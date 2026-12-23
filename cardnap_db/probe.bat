@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 증권번호 칸에 글자가 들어가는 방법을 찾습니다.
echo 크롬을 증권번호 입력 화면으로 두세요. (결제·검색은 하지 않습니다)
python cardnap.py probe
pause
