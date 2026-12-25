@echo off
chcp 65001 >nul
cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 (
    echo 未找到 Python，请先安装 Python 3.10 或更高版本。
    pause
    exit /b 1
)

python -m pip install -q pyinstaller -r requirements.txt
if errorlevel 1 (
    echo 依赖安装失败。
    pause
    exit /b 1
)

pyinstaller --noconfirm --clean --onefile --windowed ^
  --name WPSLinker ^
  --paths src ^
  --hidden-import win32com.client ^
  --hidden-import pythoncom ^
  --hidden-import pywintypes ^
  --collect-submodules openpyxl ^
  run.py

echo.
echo 生成完成：dist\WPSLinker.exe
pause
