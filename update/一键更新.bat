@echo off
setlocal
REM BiaoShuToolbox updater launcher (ASCII only, CRLF, no chcp)
REM All Chinese messages are printed by Update.ps1, not by this bat file.
set "PS1=%~dp0Update.ps1"
if not exist "%PS1%" (
  echo [ERROR] Update.ps1 not found: %PS1%
  pause
  exit /b 1
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%PS1%"
if errorlevel 1 (
  echo.
  echo [INFO] Update failed. See the PowerShell window for details.
  pause
)
exit /b %ERRORLEVEL%
