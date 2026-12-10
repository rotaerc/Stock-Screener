@echo off
chcp 65001 >nul
cd /d "%~dp0"
:: 관리자 권한 자동 요청
net session >nul 2>&1
if %errorLevel% neq 0 (
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0harden_samsung_worker.ps1"
echo.
pause
