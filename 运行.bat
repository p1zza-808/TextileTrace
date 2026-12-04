@echo off
chcp 65001 >nul
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo 首次运行，正在创建虚拟环境并安装依赖...
    python -m venv .venv || (echo 创建失败，请确认已安装 Python 并加入 PATH & pause & exit /b 1)
    ".venv\Scripts\python.exe" -m pip install opencv-python numpy pillow scikit-learn scikit-image openpyxl customtkinter
)

".venv\Scripts\python.exe" main.py %*
echo.
echo 运行结束，按任意键关闭窗口
pause >nul
