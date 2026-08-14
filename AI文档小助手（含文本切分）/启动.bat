@echo off
chcp 65001 >nul
title AI 文档助手
cd /d %~dp0

echo ==========================================
echo    AI 文档助手 - 一键启动
echo ==========================================
echo.

python -c "import openai,docx,pypdf,openpyxl,pptx,sentence_transformers,faiss,numpy" 2>nul
if errorlevel 1 (
    echo [首次运行] 检测到缺少依赖，正在自动安装（含 torch 约 2GB，请耐心等待）...
    echo 正在使用清华镜像源下载，速度更快...
    echo.
    python -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
    if errorlevel 1 (
        echo 镜像源安装失败，改用官方源重试...
        python -m pip install -r requirements.txt
    )
    if errorlevel 1 (
        echo.
        echo [安装失败] 请检查网络后重试，或手动执行：
        echo   python -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
        pause
        exit /b 1
    )
    echo 依赖安装完成。
) else (
    echo 依赖检查通过。
)

echo.
echo 正在启动 AI 文档助手...
echo.
python main.py
pause
