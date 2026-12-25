@echo off
chcp 65001 >nul
cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 (
    echo 未找到 Python，请先安装 Python 3.10 或更高版本，并在安装时勾选 "Add Python to PATH"。
    pause
    exit /b 1
)

python -m pip install -q -r requirements.txt
if errorlevel 1 (
    echo 依赖安装失败，请检查网络后重试。
    pause
    exit /b 1
)

where pythonw >nul 2>nul
if errorlevel 1 (
    python run.py
) else (
    start "" pythonw run.py
)
