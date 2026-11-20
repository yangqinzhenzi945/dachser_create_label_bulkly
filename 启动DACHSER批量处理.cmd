@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
python -u "%~dp0dachser_orders.py" "%USERPROFILE%\Desktop\dachser.xlsx"
pause
