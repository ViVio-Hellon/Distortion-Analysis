@echo off
rem  --- keep this file in CP932 (Shift-JIS) with CRLF line endings ---
chcp 932 >nul 2>&1
rem  AIM検査データツール  診断用の起動(ブラウザ版・この窓に経過を表示)。止めるときはこの窓を閉じます
setlocal
pushd "%~dp0" || (echo [エラー] フォルダに移動できません: %~dp0 & pause & exit /b 1)
title AIM検査データツール - 診断起動 (この窓は閉じないでください)
set "EXE="
if exist "AimInspectionTool.exe" set "EXE=AimInspectionTool.exe"
if not defined EXE if exist "AIM検査データツール.exe" set "EXE=AIM検査データツール.exe"
if not defined EXE (
    echo [エラー] AimInspectionTool.exe が見つかりません。start.bat と同じフォルダに置いてください。
    pause
    exit /b 1
)
"%EXE%" --browser --console %*
echo.
echo 終了コード %errorlevel%
pause
popd
