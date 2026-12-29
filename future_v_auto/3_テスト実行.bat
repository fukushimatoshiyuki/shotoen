@echo off
chcp 65001 >nul
cd /d %~dp0
echo 1: 千年亭だけ試す   2: 3館すべて
set /p A=番号を入力して Enter: 
if "%A"=="1" (py run_daily.py --only 千年亭) else (py run_daily.py)
pause
