@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist "cloudflared.exe" (
  echo [提示] 未找到 cloudflared.exe
  echo 请下载后重命名为 cloudflared.exe 放到本目录：
  echo https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-amd64.exe
  echo.
  pause
  exit /b
)
echo 正在建立公网隧道（保持本窗口和 start.bat 都运行）...
echo.
.\cloudflared.exe tunnel --url http://localhost:5000
pause
