@echo off
setlocal
set "PORT=8765"
cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 (
  echo 未找到可用的 Python。请先安装 Python 3，并确保 python 已加入 PATH。
  pause
  exit /b 1
)

start "" "http://127.0.0.1:%PORT%/"
python -u "%~dp0server.py" %PORT%
pause
