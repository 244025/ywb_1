@echo off
chcp 65001 >nul
cd /d "%~dp0"
python tencent_ads_auto_v1.0.py %*
if errorlevel 1 pause
