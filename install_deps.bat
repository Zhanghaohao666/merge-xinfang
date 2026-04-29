@echo off
chcp 65001 >nul
echo ====================================
echo   信访记录合并工具 - 一键安装依赖
echo ====================================
echo.

python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [错误] 未检测到 Python，请先安装 Python 3.8 以上版本
    echo 下载地址: https://www.python.org/downloads/
    pause
    exit /b 1
)

echo [1/2] 正在安装依赖...
pip install -r "%~dp0requirements.txt" -q
if %errorlevel% neq 0 (
    echo [错误] 依赖安装失败，请检查网络连接
    pause
    exit /b 1
)

echo [2/2] 依赖安装完成！
echo.
echo 所有依赖已就绪，可以运行合并工具了。
echo 运行命令: python "%~dp0merge_tool.py"
echo.
pause
