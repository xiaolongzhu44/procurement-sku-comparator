@echo off
chcp 65001 >nul
setlocal

cd /d "%~dp0"

REM 优先启动已打包的独立 EXE
if exist "dist\采购价格合理性比价系统.exe" (
    start "" "dist\采购价格合理性比价系统.exe"
    exit /b 0
)

if exist "dist\采购价格合理性比价系统\采购价格合理性比价系统.exe" (
    start "" "dist\采购价格合理性比价系统\采购价格合理性比价系统.exe"
    exit /b 0
)

REM 若尚未打包，则使用虚拟环境直接源码运行
if exist ".venv\Scripts\pythonw.exe" (
    start "" ".venv\Scripts\pythonw.exe" -m src.main
    exit /b 0
)

if exist ".venv\Scripts\python.exe" (
    ".venv\Scripts\python.exe" -m src.main
    exit /b 0
)

echo 未找到已打包的 EXE 或 .venv 虚拟环境。
echo 请先双击运行 "一键打包EXE.bat" 自动安装环境并生成独立 EXE。
pause
exit /b 1
