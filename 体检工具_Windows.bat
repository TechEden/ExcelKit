@echo off
chcp 65001 >nul
setlocal

cd /d "%~dp0"

echo.
echo ================================================================
echo    ExcelKit 一键体检 (Windows)
echo    目录: %CD%
echo ================================================================

set "PY=python"
if exist ".venv\Scripts\python.exe" (
    set "PY=.venv\Scripts\python.exe"
    echo   使用包内虚拟环境 .venv
) else (
    echo   使用系统 python
)

"%PY%" -V >nul 2>nul
if errorlevel 1 (
    echo.
    echo   [失败] 未检测到 Python，请先安装 Python 3.8 及以上版本
    echo   https://www.python.org/downloads/  安装时勾选 "Add Python to PATH"
    pause
    exit /b 1
)

echo.
"%PY%" -u _check_env.py

echo.
pause
