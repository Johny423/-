@echo off
chcp 65001 >nul
cd /d "%~dp0"
set DEEPSEEK_API_KEY=sk-6033370ff2c34b19ad03218850e13f1a
title 小说阅读助手

echo.
echo ============================================
echo         小说阅读助手 - 启动中...
echo ============================================
echo.

REM Check if Python exists
if not exist "C:\ProgramData\miniconda3\python.exe" (
    echo [错误] 找不到 Python，请检查路径：
    echo C:\ProgramData\miniconda3\python.exe
    echo.
    pause
    exit /b 1
)

REM Check dependencies
echo [1/3] 检查依赖...
"C:\ProgramData\miniconda3\python.exe" -c "import fastapi,uvicorn,openai,PyPDF2,docx" >nul 2>&1
if errorlevel 1 (
    echo [警告] 依赖缺失，正在安装...
    "C:\ProgramData\miniconda3\python.exe" -m pip install -r requirements.txt -q
    if errorlevel 1 (
        echo [错误] 依赖安装失败，请检查网络连接
        pause
        exit /b 1
    )
    echo [完成] 依赖安装成功
) else (
    echo [完成] 依赖完整
)

echo [2/3] 启动服务器...
start "" http://localhost:8000
echo [3/3] 浏览器已打开，请在浏览器中查看 http://localhost:8000
echo.
echo 按 Ctrl+C 停止服务器
echo ============================================
echo.

"C:\ProgramData\miniconda3\python.exe" app.py
pause
