@echo off
chcp 65001 >nul
echo ========================================
echo   格式转换软件 - 快速启动
echo ========================================
echo.

REM 检查 Python 是否安装
python --version >nul 2>&1
if errorlevel 1 (
    echo [错误] 未检测到 Python，请先安装 Python 3.8 或更高版本
    echo 下载地址: https://www.python.org/downloads/
    pause
    exit /b 1
)

echo [1/3] 检查 Python... 已安装

REM 检查依赖是否安装
python -c "import docx" >nul 2>&1
if errorlevel 1 (
    echo [2/3] 检查依赖... 未安装，正在安装...
    echo.
    pip install -r requirements.txt
    if errorlevel 1 (
        echo [错误] 依赖安装失败
        pause
        exit /b 1
    )
) else (
    echo [2/3] 检查依赖... 已安装
)

echo [3/3] 启动程序...
echo.
python gui.py

pause
