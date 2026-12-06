@echo off
chcp 65001 > nul
cd /d "%~dp0"

echo 正在检查 Python 环境...
where python >nul 2>nul
if %errorlevel% neq 0 (
    echo 未检测到 Python。
    echo 请先安装 Python 3（安装时勾选 "Add python.exe to PATH"）：
    echo https://www.python.org/downloads/
    pause
    exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
    echo 正在创建虚拟环境 .venv ...
    python -m venv .venv
    if %errorlevel% neq 0 (
        echo 创建虚拟环境失败！
        pause
        exit /b 1
    )
)

echo 正在检查依赖...
".venv\Scripts\python.exe" -m pip install -q -r requirements.txt
if %errorlevel% neq 0 (
    echo 依赖安装失败！
    pause
    exit /b 1
)

echo 启动程序...
".venv\Scripts\python.exe" excel2vcf.py

if %errorlevel% neq 0 (
    echo 程序运行出错！
    pause
    exit /b 1
)