@echo off
cd /d "%~dp0"
python AttendanceApp.py
if errorlevel 1 pause
