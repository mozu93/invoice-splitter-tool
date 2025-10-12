@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo 請求書分割ツールを起動しています...

REM GUIを起動（pythonw でバックグラウンド実行）
start "" pythonw invoice_splitter_gui.py

exit
