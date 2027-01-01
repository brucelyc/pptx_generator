@echo off
chcp 65001 >nul
"%~dp0python\python.exe" -X utf8 -B "%~dp0app\update.py" & echo. & pause & exit /b
