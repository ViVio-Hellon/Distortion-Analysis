@echo off
chcp 932 > nul
pushd "%~dp0"
echo AIM検査データツール(診断用。止めるときはこの窓を閉じます)
python start_app.py --check
if errorlevel 1 (
  echo 必要なものがそろっていません。上のメッセージを確認してください。
  pause
  popd
  exit /b 1
)
python start_app.py %*
popd
