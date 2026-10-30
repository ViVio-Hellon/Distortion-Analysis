@echo off
rem  --- keep this file in CP932 (Shift-JIS) with CRLF line endings ---
chcp 932 >nul 2>&1
rem ===================================================================
rem  AIM検査データツール 停止
rem
rem  このツールだけを止めます(同じPCの他の Python アプリは止めません)。
rem  版の入れ替えでフォルダを消す前に実行してください。動いたままだと
rem  Python がフォルダ(ログ・DB)を掴んでいて消せません。
rem
rem    stop.bat           止める(処理中の操作があれば止めずに知らせる)
rem    stop.bat --force   処理中でも止める
rem    stop.bat --status  動いているか見るだけ
rem
rem  戻り値: 0 = 止めた・動いていない / 1 = 止められなかった / 2 = 処理中なので止めなかった
rem ===================================================================
setlocal
pushd "%~dp0" || (
    echo [エラー] このフォルダに移動できませんでした: %~dp0
    pause
    exit /b 1
)
title AIM検査データツール - 停止
set "RC=1"
python --version >nul 2>&1
if errorlevel 1 (
    echo [エラー] Python が見つかりません。
    goto :failed
)
python process_manager.py %*
set "RC=%errorlevel%"
if not "%RC%"=="0" (
    echo.
    echo 止めなかったもの・止められなかったものがあります。上のメッセージを確認してください。
    echo 処理中の操作を中断してよければ、次を実行してください:
    echo     stop.bat --force
    echo.
    goto :failed
)
popd
endlocal
exit /b 0

:failed
pause
popd
endlocal & exit /b %RC%
