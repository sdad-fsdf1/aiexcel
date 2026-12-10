@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "CF="
if exist "cloudflared.exe" set "CF=cloudflared.exe"
if not defined CF if exist "cloudflared-windows-amd64.exe" set "CF=cloudflared-windows-amd64.exe"
if not defined CF (
  echo [提示] 未找到 cloudflared.exe
  echo 请下载后放到本目录（文件名 cloudflared.exe 或 cloudflared-windows-amd64.exe 均可）：
  echo https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-amd64.exe
  echo.
  pause
  exit /b
)
echo 正在建立公网隧道（保持本窗口和 start.bat 都运行）...
echo 稍等几秒会输出 https://xxx.trycloudflare.com 地址，手机用流量也能打开。
echo 注意：该地址公网可访问，用完关掉本窗口即失效。
echo.
.\%CF% tunnel --url http://localhost:5000
pause
