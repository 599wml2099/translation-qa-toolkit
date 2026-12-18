@echo off
chcp 65001 >nul
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0set_api_key.ps1"
exit /b %ERRORLEVEL%
