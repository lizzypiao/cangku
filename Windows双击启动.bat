@echo off
chcp 65001 >nul
setlocal
set PYTHONDONTWRITEBYTECODE=1
cd /d "%~dp0"

set PORT=8790
if not "%ERP_PORT%"=="" set PORT=%ERP_PORT%

echo ==================================================
echo   正在检查环境：零AI · 通用企微指令进销存工作台
echo ==================================================

REM 1. 如果本服务已在运行，直接打开浏览器
curl -s --max-time 1 http://127.0.0.1:%PORT%/api/health 2>nul | findstr "wecom-simple-erp" >nul
if %ERRORLEVEL%==0 (
    echo [已运行] 正在为您打开工作台网页 http://127.0.0.1:%PORT% ...
    start "" "http://127.0.0.1:%PORT%"
    exit /b 0
)

REM 2. 优先使用项目独立虚拟环境 .venv
if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" -c "import flask, openpyxl, reportlab, cryptography" >nul 2>&1
    if not errorlevel 1 (
        echo [启动中] 即将自动弹出浏览器 http://127.0.0.1:%PORT% ...
        ".venv\Scripts\python.exe" -B app.py
        pause
        exit /b 0
    )
)

REM 3. 检测系统 Python (兼容 py -3 与 python)
set SYS_PY=
where py >nul 2>&1
if %ERRORLEVEL%==0 (
    py -3 -c "import sys; assert sys.version_info >= (3,9)" >nul 2>&1
    if not errorlevel 1 set SYS_PY=py -3
)
if "%SYS_PY%"=="" (
    where python >nul 2>&1
    if %ERRORLEVEL%==0 (
        python -c "import sys; assert sys.version_info >= (3,9)" >nul 2>&1
        if not errorlevel 1 set SYS_PY=python
    )
)

if "%SYS_PY%"=="" (
    echo [错误] 未检测到 Python 3.9+！
    echo 请先打开 https://www.python.org/downloads/ 下载安装 Python（安装时勾选 Add Python to PATH），再双击本文件。
    pause
    exit /b 1
)

REM 4. 若系统 Python 已装齐组件直接运行，否则自动创建独立 .venv 安装
%SYS_PY% -c "import flask, openpyxl, reportlab, cryptography" >nul 2>&1
if %ERRORLEVEL%==0 (
    echo [启动中] 即将自动弹出浏览器 http://127.0.0.1:%PORT% ...
    %SYS_PY% -B app.py
    pause
    exit /b 0
)

echo [首次初始化] 正在创建独立虚拟环境 (.venv) 并自动安装所需的 4 个基础组件...
%SYS_PY% -m venv .venv
if errorlevel 1 (
    echo [错误] 创建虚拟环境失败，请检查 Python 安装是否完整。
    pause
    exit /b 1
)

".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
    echo [错误] 安装组件失败，请检查网络连接后重新双击本文件。
    pause
    exit /b 1
)

echo [安装成功] 正在启动进销存工作台 http://127.0.0.1:%PORT% ...
".venv\Scripts\python.exe" -B app.py
pause
