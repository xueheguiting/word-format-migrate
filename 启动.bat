@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 正在启动 Word 格式迁移工具…
echo 浏览器会自动打开 http://127.0.0.1:8765
start "" http://127.0.0.1:8765
python app.py
pause