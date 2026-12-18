@echo off
chcp 65001 >nul
python -X utf8 "%~dp0..\translation_qa_runner.py" %*
exit /b %ERRORLEVEL%
