@echo off
chcp 65001 >nul
rem 启动 MythFigai 本地服务（插件页面 + 公式图片识别 + PPT 原生公式插入）
cd /d "%~dp0"

if exist ".venv-ocr\Scripts\python.exe" (
  set "PY=.venv-ocr\Scripts\python.exe"
) else (
  set "PY=python"
)

if exist "%USERPROFILE%\.office-addin-dev-certs\localhost.crt" (
  echo 正在启动 MythFigai 本地服务：https://localhost:8765
) else (
  echo 正在启动 MythFigai 本地服务：http://127.0.0.1:8765
  echo [警告] 未检测到开发证书，Word 加载项要求 HTTPS，请先运行 npx office-addin-dev-certs install
)
echo 保持此窗口开启，关闭窗口即可停止服务。
echo.
"%PY%" server\app.py
pause
