@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================================
echo Excel Data Processor - Taili Mall Distribution Enhancement
echo Please put files in Desktop/ChaiBanZhuanJia folder
echo ============================================================
echo.
python main.py
pause