@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 필요한 프로그램을 설치합니다. 처음 한 번만 하면 됩니다.
python -m pip install -r requirements.txt
echo.
echo 설치가 끝났습니다. 위쪽에 빨간 오류가 없으면 성공입니다.
pause
