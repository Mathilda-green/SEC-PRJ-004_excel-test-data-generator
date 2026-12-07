@echo off
chcp 932 > nul
cd /d "%~dp0"
echo Excelテストデータ自動生成ツール (v1.1) をビルドします...
powershell -NoProfile -ExecutionPolicy Bypass -File ".\build_xlsm.ps1"
if errorlevel 1 (
    echo.
    echo ビルドが中断されました。上のエラー内容をご確認ください。
    pause
    exit /b 1
)
echo.
echo ビルドが完了しました。
pause
