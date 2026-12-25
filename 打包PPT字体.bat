@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
where python >nul 2>nul
if errorlevel 1 (
  where py >nul 2>nul
  if errorlevel 1 (
    echo 找不到 Python。请安装 Python 3.10 或更高版本。
    pause
    exit /b 1
  )
  set "PY=py -3"
) else (
  set "PY=python"
)
set "PPT=%~1"
if "%PPT%"=="" set /p "PPT=请拖入或输入 .pptx 路径："
if not exist "%PPT%" (
  echo 文件不存在：%PPT%
  pause
  exit /b 1
)
%PY% "%~dp0pptx-font-packager.py" "%PPT%"
echo.
pause
