@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Dang khoi dong Web xu ly CO - Tach PDF ^& Tao DT.txt...
start "" http://127.0.0.1:8765
python server.py 8765
pause
