@echo off
REM 启动文件转换器
cd /d "%~dp0"
.\venv\Scripts\python.exe converter.py
pause
