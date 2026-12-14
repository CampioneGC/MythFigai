@echo off
chcp 65001 >nul
setlocal

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\sideload.ps1"
if errorlevel 1 (
  echo.
  echo 注册过程中出现错误，请查看上方提示信息。
)

echo.
pause
