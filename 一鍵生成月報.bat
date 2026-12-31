@echo off
chcp 65001 >nul
cd /d "%~dp0"
python run_report.py
echo.
echo 完成。请打开 output 文件夹取报表。
pause
