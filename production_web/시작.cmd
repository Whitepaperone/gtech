@echo off
cd /d "%~dp0"
set "PYTHONPATH=%~dp0.deps;%PYTHONPATH%"
echo Open http://127.0.0.1:8000 in your browser.
python -m uvicorn app:app --host 127.0.0.1 --port 8000
pause
