@echo off
chcp 65001 >nul
"%~dp0python\python.exe" -X utf8 -B "%~dp0app\run.py" %*
echo.
pause
