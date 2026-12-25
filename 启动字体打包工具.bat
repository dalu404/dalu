@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
where pythonw >nul 2>nul
if not errorlevel 1 (
  start "" pythonw "%~dp0pptx-font-packager-gui.py"
  exit /b 0
)
where pyw >nul 2>nul
if not errorlevel 1 (
  start "" pyw -3 "%~dp0pptx-font-packager-gui.py"
  exit /b 0
)
echo 找不到 Python。请安装 Python 3.10 或更高版本，并勾选安装 tkinter。
echo 安装依赖后再次启动。详细说明见 README.md。
pause
