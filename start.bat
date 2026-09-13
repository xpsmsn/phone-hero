@echo off
chcp 65001 > nul

echo 正在检查Python环境...

where python >nul 2>nul
if %errorlevel% neq 0 (
    echo Python未安装！正在为您下载Python安装程序...
    powershell -Command "(New-Object System.Net.WebClient).DownloadFile('https://www.python.org/ftp/python/3.11.0/python-3.11.0-amd64.exe', 'python-installer.exe')"
    if %errorlevel% neq 0 (
        echo 下载Python安装程序失败！
        echo 请手动访问 https://www.python.org/downloads/ 下载安装Python。
        pause
        exit /b 1
    )
    
    echo 正在安装Python...
    python-installer.exe /quiet InstallAllUsers=1 PrependPath=1
    if %errorlevel% neq 0 (
        echo Python安装失败！
        echo 请手动访问 https://www.python.org/downloads/ 下载安装Python。
        del /f /q python-installer.exe
        pause
        exit /b 1
    )
    
    del /f /q python-installer.exe
    echo Python安装完成！
)

echo 正在检查pip是否可用...
where pip >nul 2>nul
if %errorlevel% neq 0 (
    echo 正在安装pip...
    python -m ensurepip --default-pip
    if %errorlevel% neq 0 (
        echo pip安装失败！
        pause
        exit /b 1
    )
)

echo 正在检查并安装依赖包...
pip install -r requirements.txt
if %errorlevel% neq 0 (
    echo 依赖包安装失败！
    pause
    exit /b 1
)

echo 启动程序...
python excel2vcf.py

if %errorlevel% neq 0 (
    echo 程序运行出错！
    pause
    exit /b 1
)