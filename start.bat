@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "BOOTSTRAP_PY="

REM 优先使用 D 盘上的 Python 引导创建虚拟环境，避免使用 C 盘环境
if exist "D:\VScode\python.exe" set "BOOTSTRAP_PY=D:\VScode\python.exe"

if not exist ".venv\Scripts\python.exe" (
    echo [首次运行] 正在 d:\python\excel 下创建独立虚拟环境 .venv ...
    if defined BOOTSTRAP_PY (
        "%BOOTSTRAP_PY%" -m venv .venv
    ) else (
        python -m venv .venv
    )
    if errorlevel 1 (
        echo 创建虚拟环境失败，请确认已安装 Python。
        pause
        exit /b 1
    )
)

call ".venv\Scripts\activate.bat"
echo 升级 pip 并安装依赖 ...
python -m pip install --upgrade pip -q
pip install -r requirements.txt -q
if errorlevel 1 (
    echo 依赖安装失败，请检查网络后重试。
    pause
    exit /b 1
)

echo.
echo =========================================================
echo   启动成功！别人电脑请用 局域网地址 访问
echo =========================================================
python app.py
pause
