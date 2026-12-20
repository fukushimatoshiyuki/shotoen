@echo off
chcp 65001 >nul
cd /d %~dp0
py -m pip install -r requirements.txt
echo.
echo インストール完了
pause
