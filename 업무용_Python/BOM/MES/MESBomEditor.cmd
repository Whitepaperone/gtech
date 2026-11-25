@echo off
cd /d "%~dp0"
py -3 MESBomEditor.py
if errorlevel 1 pause
