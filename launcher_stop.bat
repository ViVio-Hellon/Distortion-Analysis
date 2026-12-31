@echo off
rem  --- keep this file in CP932 (Shift-JIS) with CRLF line endings ---
chcp 932 >nul 2>&1
rem  AIM検査データツール  終了の入口(ランチャー用)。0 = 止めた / 3 = 処理中なので止めなかった / 1 = 失敗。--force で強制
rem  中身は exe の呼び出しだけ。exe の終了コードをそのまま返す(止めて待つ行は置かない。連携契約 v1 §8)
setlocal
set "EXE=%~dp0AimInspectionTool.exe"
if not exist "%EXE%" set "EXE=%~dp0AIM検査データツール.exe"
if not exist "%EXE%" (
    echo AimInspectionTool.exe が見つかりません: %~dp0
    exit /b 1
)
start "" /b /wait "%EXE%" --stop %*
exit /b %errorlevel%
