@echo off
chcp 65001 >nul
setlocal
REM 标书工具箱 - 从 GitHub 仓库更新（启动器）
REM 以隐藏窗口 + Bypass 执行策略运行 PowerShell 更新脚本
set "PS1=%~dp0Update.ps1"
if not exist "%PS1%" (
  echo 找不到更新脚本: %PS1%
  pause
  exit /b 1
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%PS1%"
exit /b %ERRORLEVEL%
