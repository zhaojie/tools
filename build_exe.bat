@echo off
chcp 65001 >nul
echo ========================================
echo  物流预报拆分工具 - Windows EXE 打包
echo ========================================
echo.

:: 检查 Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [错误] 未找到 Python，请先安装 Python 3.8+
    echo 下载地址: https://www.python.org/downloads/
    pause
    exit /b 1
)

:: 安装依赖
echo [1/3] 安装依赖...
pip install pyinstaller openpyxl -q
if errorlevel 1 (
    echo [错误] 依赖安装失败
    pause
    exit /b 1
)

:: 打包
echo [2/3] 打包中，请稍候...
pyinstaller --onefile --windowed --name "物流预报拆分工具" --icon NONE split_by_goods_gui.py

if errorlevel 1 (
    echo [错误] 打包失败
    pause
    exit /b 1
)

:: 完成
echo [3/3] 完成！
echo.
echo EXE 文件位置: dist\物流预报拆分工具.exe
echo.
pause
