@echo off
chcp 65001 >nul
cd /d %~dp0
rem ログオン中のユーザーで毎日 6:30 に実行（画面操作のためログオン状態が必要）
schtasks /create /f /tn "フューチャーV予約売上状況表" /sc daily /st 06:30 /it /tr "\"%~dp0run.bat\""
echo.
echo 登録しました。解除するときは: schtasks /delete /tn "フューチャーV予約売上状況表" /f
pause
