@echo off
chcp 65001 >nul
setlocal EnableDelayedExpansion

cd /d "%~dp0"

echo ============================================================
echo   采购SKU价格合理性比价系统 - 一键环境初始化与 EXE 打包脚本
echo ============================================================
echo.

REM 1. 检测 Python 3.10+
set "PYTHON_CMD="
where py >nul 2>&1
if %errorlevel%==0 (
    py -3 -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1
    if !errorlevel!==0 set "PYTHON_CMD=py -3"
)

if "%PYTHON_CMD%"=="" (
    where python >nul 2>&1
    if %errorlevel%==0 (
        python -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1
        if !errorlevel!==0 set "PYTHON_CMD=python"
    )
)

if "%PYTHON_CMD%"=="" (
    echo [错误] 未检测到 Python 3.10 及以上版本！
    echo 请先从 https://www.python.org/downloads/windows/ 安装 Python 3.10+，
    echo 安装时务必勾选 "Add python.exe to PATH"。
    echo.
    pause
    exit /b 1
)

echo [信息] 使用 Python：%PYTHON_CMD%
%PYTHON_CMD% --version

REM 2. 创建独立虚拟环境 .venv
if not exist ".venv\Scripts\python.exe" (
    echo.
    echo [步骤 1/4] 正在创建干净的虚拟环境 .venv ...
    %PYTHON_CMD% -m venv .venv
    if errorlevel 1 (
        echo [错误] 虚拟环境创建失败！
        pause
        exit /b 1
    )
) else (
    echo [步骤 1/4] 检测到已有虚拟环境 .venv，直接复用。
)

set "VENV_PY=.venv\Scripts\python.exe"

REM 3. 安装依赖（优先默认源，失败时自动切换清华镜像源）
echo.
echo [步骤 2/4] 正在升级 pip 并安装项目依赖...
"%VENV_PY%" -m pip install --upgrade pip >nul 2>&1
"%VENV_PY%" -m pip install --prefer-binary -r requirements.txt
if errorlevel 1 (
    echo [提示] 默认 PyPI 源安装失败，正在尝试使用清华大学镜像源重试...
    "%VENV_PY%" -m pip install --prefer-binary -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple --trusted-host pypi.tuna.tsinghua.edu.cn
    if errorlevel 1 (
        echo [错误] 依赖安装失败，请检查网络连接或代理设置！
        pause
        exit /b 1
    )
)

REM 4. 运行测试并打包单文件 EXE
echo.
echo [步骤 3/4] 正在运行自动化测试并编译独立 Windows EXE...
"%VENV_PY%" build_exe.py %*
if errorlevel 1 (
    echo.
    echo [错误] 打包过程中出现错误，请查看上方日志！
    pause
    exit /b 1
)

echo.
echo [步骤 4/4] 全部完成！
echo 可执行文件位置："%~dp0dist\采购价格合理性比价系统.exe"
echo 双击即可在任意 Windows 10/11 电脑上免安装运行。
echo.
pause
exit /b 0
