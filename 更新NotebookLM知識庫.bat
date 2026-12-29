@echo off
chcp 65001 >nul
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0export_notebooklm.ps1"
echo.
echo 按任意鍵關閉視窗...
pause >nul
