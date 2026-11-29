@echo off
chcp 65001 >nul
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0register_pc_tasks.ps1"
if "%~1" NEQ "--nopause" pause
