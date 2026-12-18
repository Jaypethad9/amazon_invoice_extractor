@echo off
cd /d "%~dp0"
python start_dashboard.py
if errorlevel 1 pause
