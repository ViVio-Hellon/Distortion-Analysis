@echo off
rem  --- keep this file in CP932 (Shift-JIS) with CRLF line endings ---
chcp 932 >nul 2>&1
rem ===================================================================
rem  AIM検査データツール 停止(デスクトップ版・ブラウザ版のどちらでも)
rem
rem  版の入れ替えでフォルダを消す前に実行してください。
rem
rem    stop.bat           止める(処理中の操作があれば止めずに知らせる)
rem    stop.bat --force   処理中でも止める
rem    stop.bat --status  動いているか見るだけ
rem
rem  戻り値: 0 = 止めた・動いていない / 1 = 止められなかった / 2 = 処理中なので止めなかった(前の版と同じ)
rem ===================================================================
setlocal
set "EXE=%~dp0AimInspectionTool.exe"
if not exist "%EXE%" set "EXE=%~dp0AIM検査データツール.exe"
if not exist "%EXE%" (
    echo AimInspectionTool.exe が見つかりません: %~dp0
    exit /b 1
)
if /i "%~1"=="--status" (
    "%EXE%" --status --text
    exit /b 0
)
"%EXE%" --stop %*
set "RC=%errorlevel%"
if "%RC%"=="3" (
    echo.
    echo 処理中の操作があるので止めませんでした。中断してよければ、次を実行してください:
    echo     stop.bat --force
    pause
    exit /b 2
)
if "%RC%"=="1" pause
exit /b %RC%
